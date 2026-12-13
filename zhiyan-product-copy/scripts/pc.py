"""产品文案·带货文案：按商品资料出详情页提纲；核对商品标题字数和堆词、文案的极限词、品类功效用语、价格和参数和资料对不上、卖点漏写、售后前后不一；出详情页分屏 Excel。
本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk
import pc_rules as R

SAMPLE_INFO = """# 商品资料：一行一个「键：值」，卖点一行一条
名称：羊毛混纺围巾
品类：服装
价格：89
原价：129
规格：长 180 厘米，宽 35 厘米，重约 150 克；燕麦色、炭灰色、酒红色
材质：30% 羊毛，70% 腈纶
适合：上班通勤、怕冷的人，也可以当披肩
不适合：羊毛过敏的人
卖点：
- 30% 羊毛混纺，比纯腈纶的暖和，不像纯羊毛那么贵
- 长 180 厘米，绕两圈还有富余，冷的时候能当披肩
- 机洗不起球，洗衣袋轻柔档
售后：七天无理由退换，送运费险
发货：48 小时内发货
"""

SAMPLE_COPY = """## 首屏
一条围巾，通勤路上的风都挡住了
羊毛混纺 · 长 180 厘米 · 到手 89 元
配图：模特在地铁口戴围巾的半身照

## 冬天出门，脖子先冷
早上等车、晚上下班，风从领口往里灌。围一条够长够厚的围巾，整个人都暖和不少。

## 30% 羊毛混纺
羊毛占 30%，比纯腈纶的暖和；剩下 70% 是腈纶，价格比纯羊毛的低一截，也不容易扎脖子。
配图：面料微距图

## 长 180 厘米，能当披肩
绕两圈还有富余，在办公室空调太冷的时候，展开就是一条小披肩。
配图：绕两圈和当披肩的对比图

## 机洗不起球
装进洗衣袋，用洗衣机的轻柔档洗，洗完平铺晾干，不起球。

## 规格
长 180 厘米，宽 35 厘米，重约 150 克。燕麦色、炭灰色、酒红色三个颜色。

## 适合谁
上班通勤、怕冷的人都适合。羊毛过敏的人不建议买。

## 售后和发货
48 小时内发货，七天无理由退换，送运费险。
"""


def show(issues):
    for lv, msg, tip in issues:
        print(f"  {lv} {msg}" + (f"：{tip}" if tip else ""))


def load_info(f):
    p = hk.need_file(f, ".txt", ".md", ".docx")
    return R.read_info(hk.read_text(p))


def cmd_sample(a):
    d = Path(a.out).expanduser() if a.out else Path(".")
    d.mkdir(parents=True, exist_ok=True)
    f1 = hk.new_path(d / "商品资料示例.md")
    f1.write_text(SAMPLE_INFO, encoding="utf-8")
    f2 = hk.new_path(d / "详情页文案示例.md")
    f2.write_text(SAMPLE_COPY, encoding="utf-8")
    print(f"商品资料：{f1}\n详情页文案：{f2}")
    print("文案里一个「## 小标题」是详情页的一屏，「配图：」写这一屏配什么图。示例里的商品和价格是编的，换成你自己的。")
    return 0


def cmd_title(a):
    info = load_info(a.info) if a.info else None
    nbad = 0
    for t in a.titles:
        issues = R.check_title(t, a.platform, a.max, info)
        print(f"{R.title_len(t):>3} 字符  {t}")
        show(issues)
        nbad += sum(1 for x in issues if x[0] == "✘")
    print(f"\n{a.platform}标题按汉字 2 个字符、字母数字 1 个算（以后台提示为准）。")
    return 1 if nbad else 0


def cmd_check(a):
    info = load_info(a.info) if a.info else None
    nbad = nall = 0
    if info:
        issues = R.check_info(info)
        print(f"【商品资料】{info['name']}，品类 {info['kind'] or '没看出来'}，价格 {R.money(info['price_n']) or '没写'}，卖点 {len(info['points'])} 条")
        if not issues:
            print("  没发现问题。")
        show(issues)
        nbad += sum(1 for x in issues if x[0] == "✘")
        nall += len(issues)
        print("")
    for f in a.files:
        p = hk.need_file(f, ".txt", ".md", ".docx")
        t = hk.read_text(p)
        issues = R.check_copy(t, info, a.kind)
        secs = R.sections(t)
        kind = R.norm_kind(a.kind) or (info or {}).get("kind") or R.guess_kind(t[:200])
        print(f"【{p.name}】{R.chars(t)} 字，{len(secs)} 屏，按{kind or '普通商品'}查")
        if not issues:
            print("  没发现问题。")
        show(issues)
        nbad += sum(1 for x in issues if x[0] == "✘")
        nall += len(issues)
        print("")
    print(f"{nbad} 个要改，{nall - nbad} 个提醒。")
    print("本机按广告法和常见平台规则查字面；食品、化妆品、保健品的功效以注册备案的内容为准，各平台规则以后台当前的提示为准。")
    return 1 if nbad else 0


def cmd_outline(a):
    info = load_info(a.info)
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".md") if a.out else Path(f"{info['name']}-详情页提纲.md"))
    price = R.money(info["price_n"])
    L = ["## 首屏", f"【待写：一句话说清楚{info['name']}给谁、解决什么】",
         " · ".join(x for x in (re.split(r"[，,；;。]", info["points"][0])[0][:16] if info["points"] else "", f"到手 {price} 元" if price else "") if x),
         "配图：【待定：商品主图或使用场景】", "",
         "## 用在什么时候", "【待写：买家什么时候会想要它，一两句痛点和场景】", ""]
    for i, pt in enumerate(info["points"] or ["【待写：卖点】"], 1):
        L += [f"## 卖点 {i}", f"资料：{pt}", "【待写：这一点给买家带来什么，用在什么场景；数字照资料写】", "配图：【待定】", ""]
    L += ["## 规格", info.get("spec") or "【待写：尺寸、重量、容量、颜色】"]
    if info.get("material"):
        L.append(f"材质 / 成分：{info['material']}")
    if info.get("origin"):
        L.append(f"产地：{info['origin']}")
    if info.get("shelf"):
        L.append(f"保质期：{info['shelf']}")
    L += ["", "## 适合谁", (f"适合：{info['fit']}" if info.get("fit") else "【待写：适合什么人、什么场景】") +
          (f"\n不适合：{info['unfit']}" if info.get("unfit") else ""), "",
          "## 售后和发货", "；".join(x for x in (info.get("ship"), info.get("after")) if x) or "【待写：几天发货、几天无理由、有没有运费险】", "",
          "## 常见问题", "【待写：买家最常问的两三个问题，比如尺码怎么选、怎么洗、多久到】", ""]
    out.write_text("\n".join(L), encoding="utf-8")
    print(f"详情页提纲：{out}（{len(info['points'])} 个卖点各一屏，「【待写】」的地方写完再用 check 核对）")
    issues = R.check_info(info)
    if issues:
        print("")
        show(issues)
    return 0


def cmd_xlsx(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    p = hk.need_file(a.file, ".txt", ".md", ".docx")
    t = hk.read_text(p)
    secs = R.sections(t)
    if not secs:
        raise hk.UserError("文案是空的")
    info = load_info(a.info) if a.info else None
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".xlsx") if a.out else Path(p.stem + "-分屏.xlsx"))
    wb = Workbook()
    ws = wb.active
    ws.title = "详情页分屏"
    ws.append(["屏", "小标题", "文案", "字数", "配图", "设计备注", "做好了"])
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FFF1E0")
    for i, s in enumerate(secs, 1):
        ws.append([i, s["head"], s["text"], R.chars(s["text"]), s["pic"], "", ""])
    n = ws.max_row
    ws.append(["合计", "", "", f"=SUM(D2:D{n})"])
    ws[f"A{n + 1}"].font = ws[f"D{n + 1}"].font = Font(bold=True)
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    for col, w in zip("ABCDEFG", (5, 18, 56, 7, 28, 20, 8)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "B2"
    ws2 = wb.create_sheet("要改的地方")
    ws2.append(["级别", "问题", "怎么改"])
    for c in ws2[1]:
        c.font = Font(bold=True)
    issues = (R.check_info(info) if info else []) + R.check_copy(t, info, a.kind)
    for x in issues:
        ws2.append(list(x))
    if not issues:
        ws2.append(["", "没发现问题", ""])
    for col, w in zip("ABC", (6, 50, 70)):
        ws2.column_dimensions[col].width = w
    for ws_ in (ws, ws2):
        ws_.page_setup.orientation = "landscape"
        ws_.page_setup.fitToWidth = 1
        ws_.page_setup.fitToHeight = 0
        ws_.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(out)
    print(f"Excel：{out}（{len(secs)} 屏，给美工按屏做图；第二页是要改的地方）")
    return 0


def doctor():
    import openpyxl
    print(f"Python {sys.version.split()[0]}，openpyxl {openpyxl.__version__}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="pc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="商品资料和详情页文案示例")
    c.add_argument("--out", help="放到哪个文件夹")
    c = s.add_parser("title", help="核对商品标题")
    c.add_argument("titles", nargs="+")
    c.add_argument("--platform", default="淘宝", help="淘宝、天猫、拼多多、抖店、快手、小红书")
    c.add_argument("--max", type=int, help="最多几个字符，不写按平台")
    c.add_argument("--info", help="商品资料，用来按品类查功效")
    c = s.add_parser("check", help="核对文案")
    c.add_argument("files", nargs="+")
    c.add_argument("--info", help="商品资料，用来核对价格、参数、卖点、售后")
    c.add_argument("--kind", help="品类：食品、化妆品、保健品、母婴、服装、家电、日用")
    c = s.add_parser("outline", help="按商品资料出详情页提纲")
    c.add_argument("info")
    c.add_argument("--out")
    c = s.add_parser("xlsx", help="详情页文案按屏列成 Excel")
    c.add_argument("file")
    c.add_argument("--info")
    c.add_argument("--kind")
    c.add_argument("--out")
    return hk.run(p, {"sample": cmd_sample, "title": cmd_title, "check": cmd_check, "outline": cmd_outline, "xlsx": cmd_xlsx}, argv)


if __name__ == "__main__":
    sys.exit(main())
