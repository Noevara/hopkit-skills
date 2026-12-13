"""专利助手：材料清单、交底书体检、期限计算、找对应的技能。不联网、不调用模型，不是法律意见。"""
from __future__ import annotations

import argparse
import calendar
import datetime as dt
import re
import sys
from pathlib import Path

import hk_route as hk

NEED = {
    "发明": ["技术领域：这个方案用在哪", "现有做法和它的缺点（最好有专利号或产品名）", "要解决的技术问题", "技术方案：每个部件或步骤、相互关系、关键参数范围", "和现有做法的区别点", "有益效果：实验数据或对比数据", "至少一个具体实施例，参数写全", "附图：结构图、流程图（带标号）", "替代方案：哪些部件或参数可以换", "是否已公开：论文、展会、销售、网上发布的日期"],
    "实用新型": ["产品名称和用途", "现有产品的缺点", "产品的形状、构造，或两者的结合（方法、材料配方不能报实用新型）", "每个部件的名称、位置和连接关系", "附图：必须有，部件带标号", "怎么用、好在哪", "是否已公开或已销售的日期"],
    "外观设计": ["产品名称和用途", "六面视图和立体图（同一比例、背景干净）", "设计要点：形状、图案还是色彩", "要不要保护色彩", "最能表明设计要点的一张图", "相似设计（最多 10 项）或成套产品", "是否已公开或已销售的日期"],
    "答复审查意见": ["审查意见通知书全文", "申请文件（权利要求书、说明书、附图）的最新版本", "通知书引用的对比文件", "发文日和收到方式（电子还是纸件）", "发明人认为的区别和没写进去的实验数据", "以前答复过的意见陈述书"],
    "防侵权": ["产品的技术方案和图纸", "在哪些国家或地区生产、销售", "上市时间", "已知的竞争对手和专利号", "哪些设计可以改"],
}
PARTS = [("技术领域", r"技术领域|所属领域"), ("背景技术", r"背景技术|现有技术"), ("要解决的问题", r"技术问题|要解决的问题|发明目的"),
         ("技术方案", r"技术方案|发明内容"), ("有益效果", r"有益效果|技术效果|优点"), ("具体实施方式", r"具体实施|实施例"), ("附图说明", r"附图说明|附图")]


def cmd_need(a):
    if a.kind not in NEED:
        raise hk.UserError("类型写其中一个：" + "、".join(NEED))
    L = [f"# {a.kind}：要准备的材料", "", *[f"- [ ] {x}" for x in NEED[a.kind]], "",
         "> 申请之前不要公开（论文、展会、朋友圈、上架销售都算），先申请再公开。"]
    out = hk.new_path(Path(a.out or f"{a.kind}材料清单.md").expanduser())
    out.write_text("\n".join(L) + "\n", encoding="utf-8")
    print("\n".join(L) + f"\n\n已写：{out}")


def cmd_check(a):
    f = hk.need_file(a.file, ".docx", ".md", ".txt")
    t = hk.read_text(f)
    must, adv = [], []
    for name, rx in PARTS:
        if not re.search(rx, t):
            (must if name in ("技术方案", "具体实施方式", "要解决的问题") else adv).append(f"没看到「{name}」")
    for i, ln in enumerate(t.splitlines(), 1):
        for m in re.finditer(r"大约|左右|若干|适量|一定的|等等|最好是|例如|优选地?|特别是|高温|低温|高强度|很薄|很宽", ln):
            adv.append(f"第 {i} 段「{m[0]}」：写进权利要求会不清楚，给出数值范围或判断标准")
        for m in re.finditer(r"国内首创|国际领先|填补空白|世界一流|独一无二|最先进|完美", ln):
            must.append(f"第 {i} 段「{m[0]}」：宣传用语，专利文件里不能写")
        if re.search(r"已(?:经)?(?:发表|公开|上市|销售|展出|投稿)|公开发表于", ln):
            must.append(f"第 {i} 段提到已公开或已销售：{ln.strip()[:30]}…，先核对日期，可能影响新颖性")
        if re.search(r"待补|TODO|XXX|【.{0,8}(待|补|填).{0,8}】", ln):
            must.append(f"第 {i} 段没写完：{ln.strip()[:30]}")
    figs = set(re.findall(r"图\s*(\d+)", t))
    if not figs:
        adv.append("没提到任何附图（实用新型必须有附图）")
    if not re.search(r"\d+(?:\.\d+)?\s*(?:℃|°C|mm|cm|nm|μm|um|MPa|kPa|Pa|rpm|%|wt%|mol|g|kg|s|min|h|Hz|V|A|W)(?![A-Za-z])", t):
        adv.append("没有带单位的参数，实施例一般要写具体数值")
    n = len(re.findall(r"[一-鿿]", t))
    L = [f"# 交底书体检：{f.name}", "", f"- 约 {n} 个汉字，提到附图 {len(figs)} 张", ""]
    if n < 800:
        adv.append("不到 800 字，方案可能写得不够细，代理人会再来问")
    for name, xs in (("必须看", must), ("建议看", adv)):
        if xs:
            L += [f"## {name}（{len(xs)}）", "", *[f"- {x}" for x in xs[:40]], ""]
            if len(xs) > 40:
                L += [f"（共 {len(xs)} 条，只列前 40 条）", ""]
    L += ["> 只按词和结构查，不判断新颖性、创造性，不是法律意见。"]
    out = hk.new_path(f.with_name(f.stem + "-体检.md"))
    out.write_text("\n".join(L) + "\n", encoding="utf-8")
    print("\n".join(L) + f"\n\n报告：{out}")


def add_months(d, n):
    y, m = divmod(d.month - 1 + n, 12)
    y, m = d.year + y, m + 1
    return dt.date(y, m, min(d.day, calendar.monthrange(y, m)[1]))


def day(s):
    try:
        return dt.date.fromisoformat(s)
    except ValueError:
        raise hk.UserError(f"日期写成 2027-05-20 这样：{s}")


def cmd_dates(a):
    rows = []
    if a.filing:
        f, p = day(a.filing), day(a.priority) if a.priority else None
        base = p or f
        if a.kind == "外观设计":
            rows += [("要求本国或外国优先权再申请", add_months(base, 6), "首次申请日起 6 个月"), ("专利权期满", add_months(f, 180 if f >= dt.date(2021, 6, 1) else 120), "申请日起 15 年" if f >= dt.date(2021, 6, 1) else "2021-06-01 以前申请的，申请日起 10 年")]
        else:
            rows.append(("要求优先权再申请（PCT、巴黎公约、本国优先权）", add_months(base, 12), "优先权日（没有就是申请日）起 12 个月"))
            if a.kind == "发明":
                rows += [("公布", add_months(base, 18), "优先权日起满 18 个月，可以请求提前公布"), ("提出实质审查请求", add_months(base, 36), "优先权日起 3 年内，逾期视为撤回"),
                         ("专利权期满", add_months(f, 240), "申请日起 20 年")]
            else:
                rows.append(("专利权期满", add_months(f, 120), "申请日起 10 年"))
            rows.append(("PCT 进入国家阶段", add_months(base, 30), "优先权日起 30 个月；中国可缴宽限费延到 32 个月，其他国家各有规定"))
    if a.notice:
        n = day(a.notice)
        got = n if a.by == "电子" else n + dt.timedelta(days=15)
        how = "电子发文，按进入电子系统的日期算（这里用发文日，以系统显示为准）" if a.by == "电子" else "纸件邮寄，按发文日加 15 天推定收到"
        m = {"一通": 4, "再通": 2, "驳回复审": 3, "授权登记": 2}[a.type]
        if a.type == "一通" and a.kind != "发明":
            m = 2  # 4 个月只适用于发明的第一次审查意见
        rows.append((f"{ {'一通': '答复第一次审查意见', '再通': '答复再次审查意见', '驳回复审': '请求复审', '授权登记': '办理登记手续'}[a.type] }", add_months(got, m), f"{how}，{m} 个月"))
    if not rows:
        raise hk.UserError("给 --filing 申请日，或者 --notice 通知书发文日")
    print("| 事项 | 最晚日期 | 怎么算的 |\n|---|---|---|")
    for n, d, w in rows:
        print(f"| {n} | {d}{'（周' + '一二三四五六日'[d.weekday()] + '）'} | {w} |")
    print("\n遇到法定休假日顺延到后一个工作日，这里没有顺延。期限以国家知识产权局的通知书和系统为准，提前一两周办，不是法律意见。")


def main(argv=None):
    p = argparse.ArgumentParser(prog="patent.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    c = s.add_parser("need", help="要准备的材料清单"); c.add_argument("kind"); c.add_argument("--out")
    c = s.add_parser("check", help="体检交底书"); c.add_argument("file")
    c = s.add_parser("dates", help="算期限")
    c.add_argument("--kind", choices=["发明", "实用新型", "外观设计"], default="发明")
    c.add_argument("--filing"); c.add_argument("--priority"); c.add_argument("--notice")
    c.add_argument("--type", choices=["一通", "再通", "驳回复审", "授权登记"], default="一通")
    c.add_argument("--by", choices=["电子", "纸件"], default="电子")
    return hk.run(p, {"need": cmd_need, "check": cmd_check, "dates": cmd_dates}, argv)


if __name__ == "__main__":
    sys.exit(main())
