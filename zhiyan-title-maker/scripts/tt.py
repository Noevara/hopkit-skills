"""起标题·爆款标题：按公众号、小红书、抖音、视频号、B站、头条的字数规矩，用十类常见标题写法（数字清单、痛点提问、
经验结果、对比、避坑、人群、教程、反常识、故事、时间）出一批标题备选；检查每个标题的字数（小红书 20、视频号短标题 6～16、
公众号 64、B站 80）、标题党（震惊、不看后悔、99% 的人不知道）、广告法极限词、功效和收益承诺、诱导点赞转发、
关键词有没有放在前面、没填的【】、几个标题太像；出标题对比表 Excel。不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk

TEXT_EXT = (".md", ".txt", ".docx", ".xlsx", ".csv")
# 平台: (硬上限, 建议下限, 建议上限, 说明)
PLAT = {
    "小红书": (20, 8, 20, "标题最多 20 个字"),
    "公众号": (64, 8, 30, "标题最多 64 个字，转发卡片和列表里大约只显示前 2 行，建议 30 字以内"),
    "抖音": (55, 8, 30, "作品标题建议 30 字以内，信息流里只露前面一截"),
    "视频号": (16, 6, 16, "短标题要 6～16 个字"),
    "B站": (80, 8, 30, "标题最多 80 个字，建议 30 字以内"),
    "头条": (30, 5, 30, "标题建议 5～30 个字"),
    "通用": (None, 6, 30, "建议 30 字以内"),
}
PLATS = tuple(PLAT)

BAIT = re.compile(r"震惊|惊呆|吓[尿哭死傻]|不看后悔|看完沉默|沉默了|泪目|哭了|炸了|疯传|转疯|刷屏了|速看|快看|马上删|删前|即将删除|赶紧看|"
                  r"刚刚|紧急|出大事|重磅|突发|太可怕|细思极恐|99\s*%\s*的人|90\s*%\s*的人|所有人都|全中国|竟然|居然|万万没想到|"
                  r"后悔没早|内部消息|绝密|曝光|真相是|一定要看|必看|必收藏|不转不是|男人看了|女人看了")
EXTREME = re.compile(r"全网最低|最低价|最便宜|最[好佳优强大全新美牛]|第一(?![次届期批轮名天位个项季节章条周步])|唯一|顶级|国家级|世界级|"
                     r"最健康|最有效|最安全|全网首发|首家|独家|极致|销量冠军|绝对|永久|万能|史无前例|100\s*%|百分百|零风险|天花板|吊打|秒杀一切")
CLAIM = re.compile(r"治疗|治愈|根治|药到病除|抗癌|防癌|降血[压糖脂]|增高|丰胸|排毒|美白|祛斑|祛痘|去皱|瘦\s*\d+\s*斤|减\s*\d+\s*斤|"
                   r"提高免疫力|不生病|百病|包过|保过|稳过|必过|包录取|稳赚|保本|躺赚|日入\s*\d+|月入\s*[\d一二三四五六七八九十几]+\s*[万千wW]?|"
                   r"年入\s*[\d一二三四五六七八九十几百]+\s*万|翻倍|暴富|一夜")
INDUCE = re.compile(r"转发|点赞|关注.{0,4}(?:领|送|抽|获取)|评论区?.{0,4}(?:扣|打)\s*\d|扣\s*1|私信.{0,4}(?:领|送|获取)|收藏.{0,4}(?:领|送)")
VULGAR = re.compile(r"性感|诱惑|暧昧|撩|身材火辣|擦边|约吗|一夜情|小三|出轨")
PLACEHOLDER = re.compile(r"【[^】]*】|×{2,}|[xX]{3,}|XX(?![a-zA-Z])|某某|TODO|待补")
BANG = re.compile(r"[!！?？]{2,}")
EMOJI = re.compile("[\U0001F300-\U0001FAFF☀-➿]")


def count(s):
    """字数：汉字、全角符号、表情算 1；连续的英文数字两个算 1（和多数平台的算法接近）"""
    s = s.strip()
    ascii_n = sum(1 for c in s if ord(c) < 128)
    return len(s) - ascii_n + (ascii_n + 1) // 2


def tlen(t):
    """标题字数；没填的【】按每处 2 个字估"""
    holes = PLACEHOLDER.findall(t)
    return count(PLACEHOLDER.sub("", t)) + 2 * len(holes)


def bigrams(s):
    s = re.sub(r"[\s\W_]+", "", s)
    return {s[i:i + 2] for i in range(len(s) - 1)} or {s}


def sim(a, b):
    x, y = bigrams(a), bigrams(b)
    return len(x & y) / max(1, len(x | y))


# ---------- 出标题 ----------

FORMULAS = [
    ("数字清单", "条数让人知道能拿到多少东西", [
        "{topic}的{num}个{tip}", "{num}个{topic}{tip}，{who}照着做就行", "{topic}，我只用这{num}招"]),
    ("痛点提问", "说出读者正在烦的事", [
        "{who}{pain}？试试这{num}个办法", "为什么你的{topic}总是{pain}？", "{pain}怎么办？{topic}从这{num}步开始"]),
    ("经验结果", "用自己的结果和用时让人信", [
        "{time}{result}，我的{topic}经验都在这", "{topic}{time}，我总结了{num}点", "从{before}到{result}，我做对了这几件事"]),
    ("对比", "同样一件事，做法不同结果不同", [
        "同样是{topic}，为什么别人能{result}", "{topic}：做对和做错差在哪", "{topic}，{num}个新手做法和{num}个老手做法"]),
    ("避坑", "提醒别犯错，比教怎么做更容易点开", [
        "{topic}别踩这{num}个坑", "{topic}之前，先弄清这{num}件事", "{who}做{topic}，最容易错在第一步"]),
    ("人群", "标题里点名是写给谁的", [
        "给{who}的{topic}指南", "{who}可以收藏的{topic}清单", "{who}的{topic}，按这个顺序来"]),
    ("教程", "讲清楚能学会什么", [
        "{topic}入门：{who}也能看懂", "{topic}怎么做？一篇讲清楚", "{topic}，{num}步做完（附清单）"]),
    ("反常识", "说一个和常见看法不一样、但你能讲清楚的观点", [
        "{topic}，不是越{more}越好", "很多人以为{topic}要{myth}，其实不用", "{topic}最重要的，不是{myth}"]),
    ("故事", "用自己的经历开头", [
        "坚持{time}，说说{topic}的真实感受", "{topic}这件事，我走过的弯路", "关于{topic}，我记下的{num}个细节"]),
    ("时间节点", "跟着季节、节日、考试、开学这类时间点", [
        "{when}前，{topic}要做的{num}件事", "{when}{topic}清单，{who}照着准备", "趁{when}，把{topic}做好"]),
]
SLOTS = {"num": "几", "tip": "方法", "who": "谁", "pain": "什么问题", "time": "多久", "result": "什么结果",
         "before": "原来怎样", "more": "怎样", "myth": "常见做法", "when": "什么时候"}
HELP = {"num": "数字（如 3）", "tip": "方法、技巧、清单……，默认「方法」", "who": "写给谁（如 上班族、宝妈）",
        "pain": "读者的烦恼（如 总迟到来不及吃）", "time": "坚持或用了多久（如 3 个月）", "result": "得到的结果（只写真实的）",
        "before": "原来的状态", "more": "反常识里「不是越……越好」的那个词（如 贵、多）", "myth": "大家以为必须做的事",
        "when": "时间点（如 开学、双 11、国庆）"}
DEFAULT_TEXT = {"tip": "方法"}


def fill(tpl, a):
    vals = {"topic": a.topic}
    for k, hint in SLOTS.items():
        v = getattr(a, k, None)
        vals[k] = v if v else (DEFAULT_TEXT.get(k) or f"【{hint}】")
    return tpl.format(**vals)


def make_titles(a):
    out = []
    dup_who = bool(a.who and a.who in a.topic)
    for name, why, tpls in FORMULAS:
        for t in tpls:
            if dup_who and "{who}" in t:
                continue
            title = fill(t, a)
            title = re.sub(r"(【[^】]+】)\1", r"\1", title)
            title = re.sub(r"总是(?:总|老是|经常)", "总是", title)
            out.append((name, why, title))
    return out


# ---------- 检查 ----------

def check_title(t, platform, kw=None):
    res = []
    hard, lo, hi, _ = PLAT[platform]
    holes = PLACEHOLDER.findall(t)
    n = tlen(t)
    if holes:
        res.append(("✘", f"有没填的地方：{'、'.join(dict.fromkeys(holes))}（字数按每处填 2 个字估）"))
    if hard and n > hard:
        res.append(("✘", f"{n} 字，{platform}最多 {hard} 字"))
    elif n > hi:
        res.append(("⚠", f"{n} 字，{platform}建议 {hi} 字以内，后面的可能显示不全"))
    if n < lo:
        res.append(("✘" if platform == "视频号" else "·", f"只有 {n} 字，太短了（{platform}{'至少' if platform == '视频号' else '建议'} {lo} 字）"))
    for m in dict.fromkeys(BAIT.findall(t)):
        res.append(("⚠", f"「{m}」是标题党写法，平台会限流或不推荐"))
    for m in dict.fromkeys(EXTREME.findall(t)):
        res.append(("⚠", f"「{m}」是广告法极限词，带货和商家号尤其要改"))
    for m in dict.fromkeys(CLAIM.findall(t)):
        res.append(("⚠", f"「{m}」是功效、收益或结果承诺，没有依据不能这么写"))
    for m in dict.fromkeys(INDUCE.findall(t)):
        res.append(("⚠", f"「{m}」是诱导点赞转发关注，平台会限流"))
    for m in dict.fromkeys(VULGAR.findall(t)):
        res.append(("⚠", f"「{m}」容易被判低俗擦边"))
    if BANG.search(t):
        res.append(("·", "连着用了几个感叹号或问号，显得夸张"))
    if platform in ("公众号", "头条", "B站") and len(EMOJI.findall(t)) > 1:
        res.append(("·", f"{platform}标题里表情太多，有的地方显示不出来"))
    if t.count("【") + t.count("「") + t.count("|") + t.count("｜") > 4:
        res.append(("·", "括号、竖线太多，看着乱"))
    if kw:
        i = t.find(kw)
        if i < 0:
            res.append(("⚠", f"标题里没有关键词「{kw}」，搜不到"))
        elif count(t[:i]) > 12:
            res.append(("·", f"关键词「{kw}」放得靠后（前面 {count(t[:i])} 字），搜索结果里可能被截掉"))
    if not re.search(r"\d|[一二两三四五六七八九十百千万]+\s*[个件步招点条种天周月年次分秒岁斤]", t) and n >= 8:
        res.append(("·", "没有数字或具体结果，可以试试加上"))
    order = {"✘": 0, "⚠": 1, "·": 2}
    return sorted(res, key=lambda x: order[x[0]])


def check_set(titles, thr=0.6):
    res = []
    seen = {}
    for i, t in enumerate(titles):
        k = re.sub(r"\s+", "", t)
        if k in seen:
            res.append(("⚠", f"第 {i + 1} 个和第 {seen[k] + 1} 个一模一样"))
        else:
            seen[k] = i
    for i in range(len(titles)):
        for j in range(i + 1, len(titles)):
            if re.sub(r"\s+", "", titles[i]) == re.sub(r"\s+", "", titles[j]):
                continue
            s = sim(titles[i], titles[j])
            if s >= thr:
                res.append(("·", f"第 {i + 1} 个和第 {j + 1} 个太像（{s:.0%} 相同），换个写法多一种选择"))
    return res


def read_titles(a):
    if a.text:
        lines = a.text.replace("\\n", "\n").splitlines()
        src = "贴的文字"
    elif a.file:
        f = hk.need_file(a.file, *TEXT_EXT)
        src = f.name
        if f.suffix.lower() == ".xlsx":
            from openpyxl import load_workbook
            ws = load_workbook(f, read_only=True, data_only=True).active
            lines = []
            for row in ws.iter_rows(values_only=True):
                cells = [str(c).strip() for c in row if c is not None and str(c).strip()]
                cand = [c for c in cells if not re.fullmatch(r"[\d.%]+|标题|序号|字数|平台|问题|选用|打分", c)]
                if cand:
                    lines.append(max(cand, key=len))
        else:
            lines = hk.read_text(f).splitlines()
    else:
        raise hk.UserError("给一个标题文件（一行一个，txt / md / Word / Excel），或者用 --text 直接贴（\\n 分行）")
    out = []
    for l in lines:
        l = re.sub(r"^\s*(?:[-*•·]|\d+[.、)）]|[（(]\d+[)）]|标题\s*\d*\s*[:：])\s*", "", l).strip()
        if l and not l.startswith("#") and not l.startswith("===="):
            out.append(l)
    if not out:
        raise hk.UserError("没读到标题：一行写一个标题")
    if len(out) > 300:
        raise hk.UserError(f"标题有 {len(out)} 个，一次最多 300 个")
    return out, src


def write_xlsx(out, rows, platform):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = Workbook()
    ws = wb.active
    ws.title = "标题对比"
    ws.append(["序号", "标题", "字数", f"{platform}上限", "必改", "建议改", "可以看看", "打分（1-5）", "选用"])
    hard = PLAT[platform][0] or PLAT[platform][2]
    for i, (t, res) in enumerate(rows, 1):
        g = {k: "；".join(m for lv, m in res if lv == k) for k in ("✘", "⚠", "·")}
        ws.append([i, t, tlen(t), hard, g["✘"], g["⚠"], g["·"], None, None])
    thin = Side(style="thin", color="C8D3CC")
    widths = [6, 40, 7, 9, 28, 34, 30, 10, 7]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w
    red = PatternFill("solid", fgColor="FBE3E3")
    yel = PatternFill("solid", fgColor="FFF4D6")
    for row in ws.iter_rows(min_row=1):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="center")
            c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
    for row in ws.iter_rows(min_row=2):
        if row[4].value:
            row[1].fill = red
        elif row[5].value:
            row[1].fill = yel
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2E6B4F")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.freeze_panes = "C2"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:1"
    dv = DataValidation(type="list", formula1='"✔"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"I2:I{len(rows) + 1}")
    dv2 = DataValidation(type="whole", operator="between", formula1="1", formula2="5", allow_blank=True)
    ws.add_data_validation(dv2)
    dv2.add(f"H2:H{len(rows) + 1}")
    ws2 = wb.create_sheet("说明")
    ws2.append(["项目", "说明"])
    ws2.append(["字数", "按平台的算法：汉字、标点、表情算 1 个，英文和数字两个算 1 个；改了标题后再跑一次 check 更新"])
    for p, (h, lo, hi, note) in PLAT.items():
        ws2.append([p, note])
    ws2.append(["怎么用", "先删掉必改的，再挑 3～5 个打分，发出去的那个在「选用」打 ✔；同一篇可以在不同平台用不同标题"])
    ws2.column_dimensions["A"].width = 10
    ws2.column_dimensions["B"].width = 80
    for row in ws2.iter_rows():
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="center")
    for c in ws2[1]:
        c.font = Font(bold=True)
    wb.save(out)


# ---------- 命令 ----------

SAMPLE = """震惊！99%的人都不知道的减肥方法，一个月瘦20斤！！！
早餐吃什么最健康？营养师告诉你答案
上班族早餐怎么吃？3个简单搭配，10分钟做好
上班族早餐怎么吃？3个简单搭配，10 分钟就能做好
转发给你关心的人，早餐这样吃一辈子不生病
早餐
【几】种早餐搭配，给【谁】的懒人清单
全网最全的早餐食谱大全，宝妈必看，看完沉默了
"""


def cmd_sample(a):
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "示例标题.txt")
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"已存：{out}\n一行一个标题，里面故意写了标题党、极限词、功效承诺、诱导转发、太短、太长、没填、太像这些问题；")
    print(f"跑 check {out.name} --platform 小红书 --kw 早餐 看看")
    return 0


def cmd_make(a):
    if not a.topic:
        raise hk.UserError("用 --topic 写这篇讲什么（比如：上班族早餐、考研英语、小户型收纳）")
    items = make_titles(a)
    hard = PLAT[a.platform][0]
    keep, drop = [], 0
    for name, why, t in items:
        if hard and tlen(t) > hard:
            drop += 1
            continue
        keep.append((name, why, t))
    lines = [f"标题备选：{a.topic}（{a.platform}：{PLAT[a.platform][3]}）", ""]
    cur = None
    for name, why, t in keep:
        if name != cur:
            lines.append(f"【{name}】{why}")
            cur = name
        res = check_title(t, a.platform, a.kw)
        flag = "" if not [r for r in res if r[0] != "·"] else "  ← " + "；".join(m for lv, m in res if lv != "·")
        lines.append(f"  {t}（{tlen(t)} 字）{flag}")
    if drop:
        lines.append(f"\n另有 {drop} 个套出来超过 {hard} 字，没列出来。")
    text = "\n".join(lines) + "\n"
    blanks = list(dict.fromkeys(re.findall(r"【([^】]+)】", "\n".join(t for _, _, t in keep))))
    safe = re.sub(r'[\\/:*?<>|\s]+', '', a.topic)[:20] or "标题"
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"标题备选_{safe}.txt")
    out.write_text(text, encoding="utf-8")
    print(text)
    if blanks:
        print(f"【】里的按实际情况换掉（{'、'.join(blanks)}）；没有的就换一个写法，不要编数字和结果。")
    print("这些是套写法出的骨架，按文章内容改成自己的话，挑几个存成一行一个的 txt 再跑 check。")
    print(f"已存：{out}")
    return 0


def cmd_check(a):
    titles, src = read_titles(a)
    rows = [(t, check_title(t, a.platform, a.kw)) for t in titles]
    print(f"检查：{src}（{len(titles)} 个标题，平台：{a.platform}，{PLAT[a.platform][3]}" + (f"，关键词：{a.kw}" if a.kw else "") + "）\n")
    bad = 0
    for i, (t, res) in enumerate(rows, 1):
        mark = "✘" if any(r[0] == "✘" for r in res) else "⚠" if any(r[0] == "⚠" for r in res) else "✔"
        bad += mark != "✔"
        print(f"{i}. {mark} {t}（{tlen(t)} 字）")
        for lv, m in res:
            print(f"     {lv} {m}")
    extra = check_set(titles)
    if extra:
        print()
        for lv, m in extra:
            print(f"{lv} {m}")
    ok = [t for t, res in rows if not any(r[0] in "✘⚠" for r in res)]
    print(f"\n{len(titles)} 个里 {len(titles) - bad} 个没有必改和建议改的问题。")
    if a.xlsx or a.out:
        out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "标题对比表.xlsx")
        write_xlsx(out, rows, a.platform)
        print(f"已存：{out}（可以打分、勾选用哪个）")
    if not ok:
        print("没有能直接用的，先按 ⚠ 改。")
    print("只查常见的字数和违规写法；平台规则会变，不保证过审核，也不保证流量。")
    return 0


def doctor():
    import openpyxl
    print(f"Python {sys.version.split()[0]}，openpyxl {openpyxl.__version__}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="tt.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="出一份写得有问题的示例标题")
    c.add_argument("--out")
    c = s.add_parser("make", help="按十类写法出标题备选")
    c.add_argument("--topic", help="这篇讲什么")
    c.add_argument("--platform", choices=PLATS, default="通用")
    c.add_argument("--kw", help="想被搜到的关键词")
    for k, hint in SLOTS.items():
        c.add_argument(f"--{k}", help=HELP[k])
    c.add_argument("--out")
    c = s.add_parser("check", help="检查标题（一行一个）")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--platform", choices=PLATS, default="通用")
    c.add_argument("--kw", help="想被搜到的关键词")
    c.add_argument("--xlsx", action="store_true", help="出标题对比表 Excel")
    c.add_argument("--out")
    return hk.run(p, {"sample": cmd_sample, "make": cmd_make, "check": cmd_check}, argv)


if __name__ == "__main__":
    sys.exit(main())
