"""写作助手：体裁模板、稿子体检、出 Word、找对应的技能。不联网、不调用模型。"""
from __future__ import annotations

import argparse
import re
import sys
from collections import Counter
from pathlib import Path

import hk_route as hk

T = {
    "工作总结": ("letter", ["一、这段时间做了什么（按重要性排，每条：做了什么、结果、数字）", "二、做得不够的（写事，不写套话）", "三、原因", "四、下一阶段：做什么、到什么程度、什么时候"]),
    "述职报告": ("letter", ["一、岗位职责", "二、履职情况：每项职责对应一两件事和结果", "三、存在的问题", "四、改进打算"]),
    "通知": ("letter", ["标题：关于……的通知", "主送单位：", "一、事由（一句话）", "二、事项：时间、地点、人员、要求", "三、联系人和电话", ">> 单位", ">> 年月日"]),
    "请示": ("letter", ["标题：关于……的请示", "主送单位（只写一个）：", "一、缘由", "二、具体事项（一文一事）", "三、妥否，请批示。", ">> 单位", ">> 年月日"]),
    "倡议书": ("letter", ["标题：……倡议书", "称呼：", "一、为什么倡议", "二、倡议内容（三到五条，能做到的）", "三、号召", ">> 倡议人", ">> 年月日"]),
    "发言稿": ("essay", ["开头：称呼和一句话点题", "第一点：观点加一个具体的人或事", "第二点：观点加一个具体的人或事", "第三点：观点加一个具体的人或事", "结尾：一句能被记住的话"]),
    "感谢信": ("letter", ["称呼：", "一、什么时候、发生了什么", "二、对方具体做了什么（写细节）", "三、对我意味着什么", ">> 署名", ">> 年月日"]),
    "道歉信": ("letter", ["称呼：", "一、我做了什么（不找理由）", "二、给你造成了什么影响", "三、我怎么补救、以后怎么避免", ">> 署名", ">> 年月日"]),
    "检讨书": ("letter", ["称呼：", "一、事情经过（时间、地点、做了什么）", "二、错在哪", "三、造成的影响", "四、改正措施（能检查的）", ">> 检讨人", ">> 年月日"]),
    "读后感": ("essay", ["一、读了什么，最触动的一处（引原文注页码）", "二、为什么触动", "三、联系自己的一件真事", "四、想法有什么变化"]),
    "心得体会": ("essay", ["一、学了什么", "二、三点体会（每点联系一件实际的事）", "三、接下来怎么做"]),
    "新闻稿": ("essay", ["标题（谁做了什么）", "导语：时间、地点、人物、事件、结果", "主体：按重要性递减", "引语：一两句现场原话（写清谁说的）", "背景"]),
    "活动方案": ("letter", ["一、目的", "二、时间、地点、参加人员", "三、流程（时间表）", "四、分工", "五、预算", "六、安全和备用方案"]),
    "议论文": ("essay", ["一、引出话题，亮明观点", "二、分论点一加论据", "三、分论点二加论据", "四、分论点三或反面论证", "五、回扣观点，落到怎么做"]),
}
CLICHE = ["众所周知", "综上所述", "不可或缺", "至关重要", "随着社会的发展", "随着科技的发展", "在当今社会", "值得注意的是", "总而言之", "赋能", "抓手", "闭环", "底层逻辑",
          "不仅仅是", "在这个快节奏的时代", "一定程度上", "具有重要意义", "添砖加瓦", "再创辉煌", "更上一层楼", "砥砺前行"]
TYPO = [("按装", "安装"), ("帐号", "账号"), ("既使", "即使"), ("必竟", "毕竟"), ("做为", "作为"), ("幅射", "辐射"), ("渡假", "度假"), ("松驰", "松弛"), ("一愁莫展", "一筹莫展"), ("迫不急待", "迫不及待"),
        ("再接再励", "再接再厉"), ("穿流不息", "川流不息"), ("谈笑风声", "谈笑风生"), ("默守成规", "墨守成规"), ("水笼头", "水龙头"), ("凑和", "凑合"), ("针贬", "针砭"), ("不径而走", "不胫而走"), ("甘败下风", "甘拜下风"), ("一如继往", "一如既往")]


def cmd_outline(a):
    if not a.genre:
        print("体裁：" + "、".join(T))
        return
    if a.genre not in T:
        raise hk.UserError("没有这个体裁的模板，有的是：" + "、".join(T))
    L = [f"# {a.title or a.genre}", ""]
    for x in T[a.genre][1]:
        L += ([x, ""] if x.startswith(">>") else [f"## {x}", "", "【待填写】", ""])
    out = hk.new_path(Path(a.out or f"{a.title or a.genre}-提纲.md").expanduser())
    out.write_text("\n".join(L), encoding="utf-8")
    print("\n".join(L) + f"\n已写：{out}")


def check(t):
    res = []
    for i, ln in enumerate(t.splitlines(), 1):
        for w, ok in TYPO:
            if w in ln:
                res.append(("必须改", f"第 {i} 段「{w}」应为「{ok}」"))
        if re.search(r"【[^】]{0,10}(待|填|补)[^】]{0,10}】|TODO|XXX", ln):
            res.append(("必须改", f"第 {i} 段没写完：{ln.strip()[:24]}"))
        for m in re.finditer(r"[一-鿿][,;!?:](?=[一-鿿])", ln):
            res.append(("建议改", f"第 {i} 段「{m[0]}」后面用了英文标点"))
        if re.search(r"。。|，，|、、|！！！", ln):
            res.append(("建议改", f"第 {i} 段标点重复"))
        for m in re.finditer(r"([一-鿿]{2,4})\1", ln):
            if len(set(m[1])) > 1:
                res.append(("建议改", f"第 {i} 段「{m[0]}」可能是重复打字"))
        for s in re.split(r"[。！？!?]", ln):
            n = len(re.findall(r"[一-鿿]", s))
            if n > 80:
                res.append(("建议改", f"第 {i} 段有 {n} 字的长句：{s.strip()[:20]}…"))
    for w in CLICHE:
        if t.count(w):
            res.append(("建议改", f"套话「{w}」{t.count(w)} 处，删掉或换成具体的事"))
    ps = [p.strip() for p in t.splitlines() if len(p.strip()) >= 20]
    for p, n in Counter(ps).items():
        if n > 1:
            res.append(("必须改", f"同一段出现 {n} 次：{p[:20]}…"))
    heads = Counter(p[:4] for p in ps if not p.startswith(("#", "|")))
    for h, n in heads.items():
        if n >= 3:
            res.append(("建议改", f"{n} 段都以「{h}」开头"))
    if not re.search(r"\d", t):
        res.append(("建议改", "全文没有一个数字，工作类文书最好有时间、数量"))
    return res


def cmd_check(a):
    f = hk.need_file(a.file, ".docx", ".md", ".txt")
    t = hk.read_text(f)
    n = len(re.findall(r"[一-鿿]", t)) + len(re.findall(r"[A-Za-z0-9]+", t))
    res = check(t)
    L = [f"# 稿子体检：{f.name}", "", f"- {n} 字，念出来约 {n / 240:.1f} 分钟（每分钟 240 字）"]
    if a.words and abs(n - a.words) > a.words * 0.1:
        res.append(("必须改", f"要求 {a.words} 字，现在 {n} 字，差 {n - a.words:+d}"))
    L.append("")
    for lv in ("必须改", "建议改"):
        xs = [x for g, x in res if g == lv]
        if xs:
            L += [f"## {lv}（{len(xs)}）", "", *[f"- {x}" for x in xs[:40]], ""]
            if len(xs) > 40:
                L += [f"（共 {len(xs)} 条，只列前 40 条）", ""]
    if not res:
        L.append("这几项没查出问题。")
    L += ["> 只查常见错字、标点、长句、重复和套话，查不全，定稿前请本人再读一遍。"]
    out = hk.new_path(f.with_name(f.stem + "-体检.md"))
    out.write_text("\n".join(L) + "\n", encoding="utf-8")
    print("\n".join(L) + f"\n\n报告：{out}")


def cmd_docx(a):
    from zy_docx import md_to_docx
    f = hk.need_file(a.file, ".md", ".txt")
    t = hk.read_text(f)
    if "【待填写】" in t:
        print(f"⚠ 还有 {t.count('【待填写】')} 处【待填写】")
    kind = T[a.genre][0] if a.genre in T else "letter"
    out = hk.new_path(Path(a.out).expanduser() if a.out else f.with_suffix(".docx"))
    md_to_docx(t, out, kind=kind)
    print(f"已写：{out}")


def main(argv=None):
    p = argparse.ArgumentParser(prog="writing.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    c = s.add_parser("outline", help="出某个体裁的提纲"); c.add_argument("genre", nargs="?"); c.add_argument("--title"); c.add_argument("--out")
    c = s.add_parser("check", help="体检稿子"); c.add_argument("file"); c.add_argument("--words", type=int)
    c = s.add_parser("docx", help="Markdown 出 Word"); c.add_argument("file"); c.add_argument("--genre"); c.add_argument("--out")
    return hk.run(p, {"outline": cmd_outline, "check": cmd_check, "docx": cmd_docx}, argv)


if __name__ == "__main__":
    sys.exit(main())
