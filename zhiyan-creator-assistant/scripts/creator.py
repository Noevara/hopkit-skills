"""自媒体助手：内容提纲、成品前的文案体检、时长估算、找对应的技能。不联网、不调用模型。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk

PLAT = {
    "小红书": dict(title=20, body=1000, parts=["标题（≤20 字，写清给谁、解决什么）", "开头两行：结果或反差", "正文：3～5 个小点，每点一句结论加一个自己的例子", "结尾：一个具体的问题", "话题 3～6 个", "封面：一句大字，3:4 竖图"]),
    "公众号": dict(title=64, body=20000, parts=["标题（前 14 字说完重点）", "摘要（≤120 字）", "开头：一个真实场景", "正文：3～4 节，每节小标题就是结论", "出处：数据和引文写来源", "结尾：一句总结和下一步", "封面：2.35:1 横图加 1:1 方图"]),
    "抖音": dict(title=30, body=300, parts=["前 3 秒：直接说结论或冲突", "第 4～10 秒：为什么值得看完", "中段：3 个点，每点不超过 15 秒", "结尾：一句收束加一个问题", "画面：每句配什么镜头", "标题和话题"]),
    "视频号": dict(title=30, body=1000, parts=["前 5 秒：说清这条讲什么", "中段：一个完整的小故事或三步做法", "结尾：一句能转发给朋友的话", "简介和话题"]),
    "知乎": dict(title=0, body=20000, parts=["先答：一段话给结论", "为什么：依据和出处", "分情况：什么时候不成立", "自己的经历", "延伸阅读"]),
    "B站": dict(title=80, body=2000, parts=["开头 10 秒：这期解决什么", "分段：每段一个小标题，做成时间轴", "演示：能录屏就不念稿", "总结：三句话", "简介：资料来源", "封面：16:9"]),
}
ABS = re.compile(r"全网第一|全国第一|第一品牌|最(?:好|佳|强|优|低价|便宜|先进|权威)|唯一|顶级|极致|国家级|世界级|史上|绝对|100%|百分之百|永久|万能|独家|首选|NO\.?1", re.I)
PROMISE = re.compile(r"包(?:过|会|赚|录取|上岸|就业)|稳赚|月入\s*\S{0,4}万|躺赚|保证(?:录用|上岸|瘦|涨粉|有效)|根治|治愈|零风险|无副作用|[\d一二三四五六七八九十半两]+\s*(?:天|周|个?月)(?:就|能|可以)?(?:瘦|涨粉|见效|变白|美白)")
LEAD = re.compile(r"加\s*(?:我)?\s*(?:微信|V信|vx|wx)|私信领|二维码|扫码|进群|Q群|微信号", re.I)
PRIV = re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)|(?<!\d)\d{17}[\dXx](?!\d)")
SRC = re.compile(r"研究(?:表明|显示|发现)|据统计|数据显示|专家(?:说|表示|指出)|科学证明")


def scan(text, plat):
    out = []
    for i, ln in enumerate(text.splitlines(), 1):
        for rx, lv, why in ((PRIV, "必须改", "像手机号或身份证号"), (PROMISE, "必须改", "收入、效果类承诺"), (ABS, "建议改", "广告法绝对化用语"),
                            (LEAD, "必须改" if plat in ("小红书", "抖音") else "建议改", "站外导流"), (SRC, "建议改", "没写是谁的研究、哪里的数据")):
            for m in rx.finditer(ln):
                w = m[0] if rx is not PRIV else m[0][:3] + "****" + m[0][-2:]
                out.append((lv, f"第 {i} 行「{w}」：{why}"))
    if not re.search(r"我|咱", text):
        out.append(("建议改", "通篇没有「我」，没有本人经历，容易被判同质化"))
    return out


def cmd_brief(a):
    if a.platform not in PLAT:
        raise hk.UserError("平台写其中一个：" + "、".join(PLAT))
    c = PLAT[a.platform]
    L = [f"# {a.topic}（{a.platform}提纲）", "", "## 先想清楚", "", "- 给谁看：", "- 看完能做什么：", "- 我自己的经历或素材：", "- 数据和说法的出处：", "", "## 结构", ""]
    for x in c["parts"]:
        L += [f"### {x}", "", "", ""]
    L += ["## 发之前", "", f"- 标题不超过 {c['title']} 字" if c["title"] else "- 回答开头先给结论", f"- 正文不超过 {c['body']} 字", "- 用了 AI 图、AI 配音的，发布时勾选平台的 AI 声明", "- 用 check 命令过一遍违禁词"]
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path(f"{re.sub(r'[^0-9A-Za-z一-鿿]+', '_', a.topic)[:24]}-{a.platform}提纲.md"))
    out.write_text("\n".join(L) + "\n", encoding="utf-8")
    print("\n".join(L) + f"\n\n已写：{out}")


def cmd_check(a):
    if a.platform and a.platform not in PLAT:
        raise hk.UserError("平台写其中一个：" + "、".join(PLAT))
    f = hk.need_file(a.file, ".md", ".txt", ".docx")
    text = hk.read_text(f)
    res = scan(text, a.platform)
    n = len(re.sub(r"\s|[#*>`|-]", "", text))
    if a.platform:
        c = PLAT[a.platform]
        head = next((x.lstrip("# ").strip() for x in text.splitlines() if x.strip()), "")
        if c["title"] and len(head) > c["title"]:
            res.append(("必须改", f"标题（第一行）{len(head)} 字，{a.platform}上限 {c['title']} 字"))
        if n > c["body"]:
            res.append(("必须改", f"全文 {n} 字，{a.platform}上限约 {c['body']} 字"))
    print(f"{f.name}：{n} 字，念出来约 {n / 4.5:.0f} 秒（每秒 4.5 字）")
    for lv in ("必须改", "建议改"):
        xs = [t for g, t in res if g == lv]
        if xs:
            print(f"\n{lv}（{len(xs)}）")
            print("\n".join("- " + x for x in xs))
    if not res:
        print("没查出违禁词、承诺、导流和个人信息。")
    print("\n只按词查，不判断事实真假；完整的发布前检查用 hopkit-publish-check。")
    return 1 if any(g == "必须改" for g, _ in res) else 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="creator.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    c = s.add_parser("brief", help="出一份某平台的内容提纲")
    c.add_argument("topic"); c.add_argument("--platform", default="小红书"); c.add_argument("--out")
    c = s.add_parser("check", help="文案体检：违禁词、承诺、导流、字数、时长")
    c.add_argument("file"); c.add_argument("--platform")
    return hk.run(p, {"brief": cmd_brief, "check": cmd_check}, argv)


if __name__ == "__main__":
    sys.exit(main())
