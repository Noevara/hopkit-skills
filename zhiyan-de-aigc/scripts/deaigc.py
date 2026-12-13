"""去 AI 味：逐段标出套话、空话、排比、口号、连接词、句长整齐、聊天残留，列出要作者补的内容。不联网、不调用模型，不给 AI 率。"""
from __future__ import annotations

import argparse
import re
import statistics
import sys
from pathlib import Path

import hk_route as hk

KINDS = (".docx", ".md", ".txt")
MUST = [
    (re.compile(r"以下是[^。\n]{0,20}(润色|修改|改写|优化|版本|内容|文案)|希望(以上|这些)?[^。\n]{0,8}对(你|您)有所?帮助|如果(你|您)(还)?需要[^。\n]{0,24}(随时|告诉我)"), "聊天残留，整句删"),
    (re.compile(r"作为(一个|一名)?\s*(AI|人工智能|语言模型)|截至我的知识|\bAs an AI\b|\bI hope this helps\b|\bHere is (?:a|the|your)\b", re.I), "AI 自称或聊天残留，整句删"),
    (re.compile(r"【(此处|插入|待补|请补|请填|填写)[^】]{0,30}】|\[(?:insert|citation needed)[^\]]{0,30}\]", re.I), "没填的占位符"),
    (re.compile("[​‌‍⁠᠎]"), "看不见的零宽字符，清掉"),
]
PHRASES = [
    (r"随着[^，。；]{1,20}的?(不断|快速|飞速|迅猛|日益|蓬勃)?(发展|进步|普及|推进)", "随着……的发展"),
    (r"在当今|当今社会|在这个[^，。]{1,12}的时代|信息爆炸的时代", "时代铺垫"),
    (r"具有(十分|非常|极其)?重要的?(理论|现实|实践)?(意义|价值)|(发挥|起)着?(越来越|至关)?(重要|关键)的?作用", "意义、作用类空话"),
    (r"至关重要|不可或缺|举足轻重|不容忽视|毋庸置疑|众所周知|显而易见", "断言代替理由"),
    (r"值得(注意|一提|关注)的是|需要(注意|指出)的是|总而言之|总的来说|综上所述|由此可见|不难发现", "提示语、总结语"),
    (r"赋能|抓手|闭环|底层逻辑|颗粒度|全方位|多维度|全链路|深度融合|生态体系", "行业黑话"),
    (r"提供了?(新的|有益的|全新的)?(思路|视角|参考|借鉴|启示)|奠定了?[^，。]{0,6}基础|注入(新的?)?(活力|动力)", "结果说不具体"),
    (r"宛如|仿佛一[幅首曲场]|交织(成|在一起)|一[场幅曲][^，。]{0,10}(盛宴|画卷|交响)|点亮[^，。]{0,8}(人生|生活|未来)|治愈(了|人心)", "文艺腔套话"),
    (r"让我们(一起|携手|共同)|未来可期|砥砺前行|扬帆起航|不负韶华|星辰大海", "口号结尾"),
    (r"建议收藏|干货满满|一文(读懂|看懂|讲透)|保姆级|你以为[^。？]{2,20}其实", "自媒体模板句"),
    (r"在一定程度上|有助于|有望|或许能够", "含糊"),
]
PHRASES = [(re.compile(a), b) for a, b in PHRASES]
NOTBUT = re.compile(r"(?:不是|并非|不在于)[^。；！？\n]{1,30}[，,]?\s*(?:而是|而在于)|不(?:仅|仅仅|只|只是|光)(?:是)?[^。；！？\n]{1,30}[，,]\s*(?:更|还|也|而且)")
TRIPLE = re.compile(r"([一-鿿]{2,8})、([一-鿿]{2,8})(?:、|和|与|以及)([一-鿿]{2,8})")
CONN = re.compile(r"^(首先|其次|再次|最后|此外|另外|同时|与此同时|然而|因此|所以|总之|综上|可见|具体来说|换言之|一方面|另一方面|不仅如此|更重要的是|总的来说|在此基础上|当然)")
CLOSE = re.compile(r"^(总之|总而言之|总的来说|综上|由此可见|可以说|因此，?这|归根结底|说到底)")
EVAL = re.compile(r"重要|关键|显著|有效|广泛|深远|巨大|核心|积极|突出|不断|深刻|优质|卓越|丰富|独特")
FACT = re.compile(r"\d|[一二三四五六七八九十两几]+(?:个|次|天|年|月|周|元|块|人|家|分钟|小时|公里|斤|页|遍)|[「“\"][^」”\"]{2,}[」”\"]|\[\d+\]|《[^》]+》|[A-Z][A-Za-z0-9]+|昨天|今天|上周|上个月|去年|那天|我(?:妈|爸|同事|老板|导师|朋友|客户)")


def sentences(t):
    return [s.strip() for s in re.split(r"(?<=[。！？!?])", t) if len(s.strip()) >= 4]


def zh(t):
    return len(re.findall(r"[一-鿿]", t))


def look(p):
    """一段 → (必须改, [(痕迹, 分)], 要补的)"""
    must = [f"{why}：{m[0][:24]!r}" if "零宽" not in why else why for rx, why in MUST for m in [rx.search(p)] if m]
    tr, ask = [], []
    for rx, why in PHRASES:
        m = rx.search(p)
        if m:
            tr.append((f"{why}「{m[0][:16]}」", 1))
    n = len(NOTBUT.findall(p))
    if n:
        tr.append((f"「不是……而是……」「不仅……更……」式对举 {n} 处", min(n, 2)))
    if len(TRIPLE.findall(p)) >= 2:
        tr.append((f"三项并列 {len(TRIPLE.findall(p))} 处", 1))
    ss = sentences(p)
    if len(ss) >= 3:
        c = sum(bool(CONN.match(s)) for s in ss)
        if c >= 2 and c / len(ss) >= 0.5:
            tr.append((f"{len(ss)} 句里 {c} 句以连接词开头", 1))
    parts = [x.strip() for x in re.split(r"[，,；;。！？]", p) if zh(x) >= 4]
    heads = [x[:2] for x in parts]
    top = max((heads.count(h), h) for h in heads) if heads else (0, "")
    if len(parts) >= 3 and top[0] >= 3 and top[0] / len(parts) >= 0.4:
        tr.append((f"排比：{top[0]} 个分句都以「{top[1]}」开头", 1))
    lens = [zh(s) for s in ss]
    if len(lens) >= 5 and statistics.mean(lens) and statistics.pstdev(lens) / statistics.mean(lens) < 0.25:
        tr.append(("句子长短差不多", 1))
    if len(ss) >= 2 and CLOSE.match(ss[-1]):
        tr.append(("段尾又总结一遍", 1))
    if p.count("——") >= 2:
        tr.append((f"破折号 {p.count('——')} 处", 1))
    facts, ev = len(FACT.findall(p)), len(EVAL.findall(p))
    if zh(p) >= 60 and facts == 0:
        tr.append(("整段没有一个数字、时间、人、原话", 2 if ev >= 2 else 1))
        ask += ["这段说的是哪一次、什么时候、在哪、跟谁？", "有没有一个数（多少、多久、花了多少、差多少）？"]
    if any("空话" in t or "不具体" in t or "断言" in t for t, _ in tr):
        ask.append("你为什么这么说？见过的一件事、查到的一个出处，都行")
    if any("口号" in t or "总结" in t or "模板" in t for t, _ in tr):
        ask.append("去掉这句，读者还缺什么？你自己真想留给他的一句话是什么？")
    if ev >= 3 and facts:
        ask.append("「重要」「有效」「显著」换成什么变了、变了多少")
    return must, tr, list(dict.fromkeys(ask))[:3]


def scan(text):
    ps = [p.strip() for p in text.splitlines() if p.strip()]
    out = []
    for i, p in enumerate(ps, 1):
        if p.startswith(("#", "|", ">", "```")) or zh(p) < 15:
            must = [why for rx, why in MUST if rx.search(p)]
            out.append((i, p, must, [], []))
            continue
        out.append((i, p, *look(p)))
    return out


def pts(tr):
    return sum(x for _, x in tr)


def cmd_check(a):
    f = hk.need_file(a.file, *KINDS)
    rs = scan(hk.read_text(f))
    if not rs:
        raise hk.UserError("文件里没有文字")
    must = [r for r in rs if r[2]]
    heavy = sorted((r for r in rs if pts(r[3]) >= 3), key=lambda r: -pts(r[3]))
    light = [r for r in rs if 1 <= pts(r[3]) < 3]
    L = [f"# AI 味标注：{f.name}", "", f"- 共 {len(rs)} 段；必须改 {len(must)} 段，痕迹集中 {len(heavy)} 段，有一点 {len(light)} 段", "- 这不是 AI 率，也不预测任何检测系统的结果", ""]
    if must:
        L += ["## 必须改", "", *[f"- 第 {r[0]} 段：{'；'.join(r[2])}" for r in must], ""]
    if heavy:
        L += ["## 痕迹集中的段（从多到少）", ""]
        for r in heavy[:30]:
            L += [f"### 第 {r[0]} 段：{r[1][:30]}…", "", *[f"- {t}" for t, _ in r[3]]]
            L += (["", "要你补的：", *[f"- {q}" for q in r[4]]] if r[4] else []) + [""]
        if len(heavy) > 30:
            L += [f"（共 {len(heavy)} 段，只列前 30 段）", ""]
    if light:
        L += ["## 有一点，看一眼就行", "", *[f"- 第 {r[0]} 段：{'；'.join(t for t, _ in r[3])}" for r in light[:40]], ""]
    if not (must or heavy or light):
        L += ["这几项没标出什么。", ""]
    L.append("> 人写的文章也会有这些写法，单独一处不说明什么，集中在一段里才值得改。")
    out = hk.new_path(Path(a.out).expanduser() if a.out else f.with_name(f.stem + "-AI味标注.md"))
    out.write_text("\n".join(L) + "\n", encoding="utf-8")
    print("\n".join(L) + f"\n\n报告：{out}")


def numbers(t):
    return set(re.findall(r"\d+(?:\.\d+)?%?", t.replace("％", "%")))


def cmd_diff(a):
    f, g = hk.need_file(a.old, *KINDS), hk.need_file(a.new, *KINDS)
    o, n = hk.read_text(f), hk.read_text(g)
    notes = "\n".join(hk.read_text(hk.need_file(x, *KINDS)) for x in a.notes or [])
    so, sn = sum(pts(r[3]) for r in scan(o)), sum(pts(r[3]) for r in scan(n))
    print(f"痕迹：改前 {so} 处分，改后 {sn} 处分（只是这几项规则的合计，不是 AI 率）")
    print(f"字数：改前 {zh(o)}，改后 {zh(n)}")
    new = sorted(numbers(n) - numbers(o) - numbers(notes))
    if new:
        print("✘ 改后新冒出来、原文和作者补的内容里都没有的数字：" + "、".join(new))
    names = sorted(set(re.findall(r"《[^》]+》|[「“\"][^」”\"]{4,}[」”\"]", n)) - set(re.findall(r"《[^》]+》|[「“\"][^」”\"]{4,}[」”\"]", o + notes)))
    if names:
        print("✘ 改后新冒出来的书名、引语：" + "、".join(x[:30] for x in names))
    left = [(r[0], r[2]) for r in scan(n) if r[2]]
    if left:
        print("✘ 改后还有必须改的：" + "；".join(f"第 {i} 段 {m[0]}" for i, m in left))
    if not (new or names or left):
        print("✔ 没有新冒出来的数字、书名、引语。别的事实（人、地点、经过）查不全，请作者本人再读一遍。")
        return 0
    return 1


def main(argv=None):
    p = argparse.ArgumentParser(prog="deaigc.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    c = s.add_parser("check", help="逐段标痕迹"); c.add_argument("file"); c.add_argument("--out")
    c = s.add_parser("diff", help="改前改后对比"); c.add_argument("old"); c.add_argument("new"); c.add_argument("--notes", nargs="+")
    return hk.run(p, {"check": cmd_check, "diff": cmd_diff}, argv)


if __name__ == "__main__":
    sys.exit(main())
