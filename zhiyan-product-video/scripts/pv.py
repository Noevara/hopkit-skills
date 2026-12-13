"""产品视频·带货视频：按商品资料和卖点出短视频脚本骨架（开头钩子、痛点、卖点、价格机制、催单），
按类目核对不能说的功效和极限词、价格和页面是否一致、规格有没有写、虚假促销、站外导流；
检查商品图（尺寸、主体占比、白底、清晰度、多张是否一个风格）；出分镜表 Excel、字幕 srt、
配音纯文本。不联网、不上传图片；图生视频转到 hopkit-video-clip（收费）。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk

SPEED = 4.2
SUB_MAX = 16
LONG = 26
HOOK = 15

LIMIT = ["最好", "最佳", "最强", "最大", "最高", "最低", "第一", "唯一", "顶级", "国家级", "世界级",
         "绝对", "100%", "百分百", "永久", "终身", "包治", "治愈", "治疗", "根治", "药到病除",
         "减肥不反弹", "躺瘦", "稳赚", "保本", "零风险", "包过", "必过", "全网最低", "史上最低"]
DIVERT = ["加微信", "加我微信", "私信我", "扫码", "扫二维码", "点击链接", "主页链接", "评论区扣", "扣1", "扣 1", "VX", "vx"]
PRESSURE = ["最后一天", "仅剩", "只剩", "抢完为止", "史上最低", "原价", "划线价", "错过不再", "限时秒杀", "库存告急"]

# 类目：(要讲的卖点维度, 不能说的)
CATS = {
    "食品": (["配料和成分", "口感和吃法", "规格和净含量", "保质期和储存", "产地或工艺"],
             "不能说治疗、降三高、增强免疫力、排毒；不写「纯天然」「零添加」这种没有依据的"),
    "美妆": (["成分", "适合什么肤质", "怎么用", "规格", "备案或检测"],
             "美白、祛斑、祛痘、防脱、抗皱属于特殊功效，没有特证不能写；不承诺「几天见效」"),
    "服装": (["面料", "版型和尺码", "适合的身材和场合", "颜色", "洗护"],
             "不写「显瘦十斤」「不挑身材」这种绝对话；尺码表要能对上"),
    "家电": (["功率和容量", "能效", "怎么用", "噪音或尺寸", "保修和售后"],
             "不虚标参数；不写「省电 80%」这种没依据的数字"),
    "母婴": (["适用月龄", "材质和安全标准", "怎么用", "清洗消毒", "规格"],
             "不能写「替代母乳」「治疗湿疹」；适用月龄和警示语不能省"),
    "数码": (["参数", "兼容性", "续航或性能", "配件", "保修"],
             "不虚标跑分和续航；兼容机型要写清楚不支持哪些"),
    "家居": (["尺寸和材质", "怎么安装", "承重或容量", "清洁", "适用场景"],
             "不写「承重无限」「永不生锈」；尺寸要写清内径外径"),
    "其他": (["是什么", "怎么用", "规格", "和别家比好在哪", "售后"],
             "不写做不到的承诺；参数、价格、活动以商品页为准"),
}

ALIAS = {"零食": "食品", "饮料": "食品", "护肤": "美妆", "化妆品": "美妆", "衣服": "服装", "鞋": "服装",
         "电器": "家电", "小家电": "家电", "奶粉": "母婴", "玩具": "母婴", "手机": "数码", "电脑": "数码",
         "家具": "家居", "日用": "家居"}


def get_cat(c):
    c = (c or "其他").strip()
    if c in CATS:
        return c, CATS[c]
    for k, v in ALIAS.items():
        if k in c:
            return v, CATS[v]
    return "其他", CATS["其他"]


def count(s):
    return len(re.findall(r"[0-9A-Za-z一-鿿]", s))


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:24] or "产品视频"


def out_file(o, default):
    return hk.new_path(Path(o).expanduser() if o else Path.cwd() / default)


def fmt_t(x):
    m, s = divmod(max(0, round(x)), 60)
    return f"{m}:{s:02d}" if m else f"{round(x, 1)} 秒"


def srt_t(x):
    ms = max(0, round(x * 1000))
    h, ms = divmod(ms, 3600000)
    m, ms = divmod(ms, 60000)
    s, ms = divmod(ms, 1000)
    return f"{h:02d}:{m:02d}:{s:02d},{ms:03d}"


def sentences(text):
    return [x.strip() for x in re.split(r"[。！？!?；;\n]+", text) if x.strip()]


def paragraphs(text):
    ps, name, buf = [], None, []
    for line in text.splitlines():
        m = re.match(r"^#{1,3}\s*(.+?)\s*$", line)
        if m:
            if buf:
                ps.append((name or "正文", "\n".join(buf)))
            name, buf = m.group(1), []
        elif line.strip():
            buf.append(line.strip())
    if buf:
        ps.append((name or "正文", "\n".join(buf)))
    return ps


def load(a):
    if a.text:
        return "产品视频脚本", a.text.replace("\\n", "\n")
    if not a.file:
        raise hk.UserError("给一个脚本文件（md、txt、Word），或者用 --text 直接贴")
    f = hk.need_file(a.file, ".md", ".txt", ".docx")
    t = hk.read_text(f)
    title = next((x.strip("# ").strip() for x in t.splitlines() if x.strip()), "产品视频脚本")
    return title, t


# ---------- 出脚本骨架 ----------

def script_md(cat, product, seconds, price, points, platform):
    _, (dims, ban) = get_cat(cat)
    total = round(seconds * SPEED)
    segs = [("开头钩子", 0.12, "第一句就说价格、赠品或者最具体的使用场景，不要「大家好」"),
            ("痛点", 0.18, "什么情况下需要它；说一个用户现在的麻烦"),
            ("卖点", 0.40, "挑两三个点，每个点配一个可核对的信息（参数、成分、尺寸、实测）"),
            ("价格机制", 0.20, "原价、到手价、赠品、怎么买；和商品页对得上"),
            ("催单", 0.10, "活动什么时候结束、库存多少；只说真的")]
    lines = [f"# 产品视频脚本骨架：{product or '【商品名】'}", "",
             f"类目：{cat}　目标时长：{seconds:g} 秒　语速：每秒 {SPEED} 字　全文约 {total} 字", ""]
    if price:
        lines.append(f"价格：{price}")
    if points:
        lines.append("要讲的卖点：" + "；".join(points))
    if platform:
        lines.append(f"投放平台：{platform}")
    lines += ["", f"> 这个类目不能说的：{ban}", "> 一句一个信息，一句不超过 25 字；写完跑 check。", "",
              f"## 卖点维度（{cat}）", "", "- " + "、".join(dims), ""]
    t = 0.0
    for n, ratio, what in segs:
        d = max(2.0, seconds * ratio)
        w = max(6, round(d * SPEED))
        lines += [f"## {n}（{fmt_t(t)}–{fmt_t(t + d)}，约 {w} 字）", "", f"- 这段要做的：{what}", "", "（写 1～3 句）", ""]
        t += d
    lines += ["## 收尾要求", "", "- 结尾给一个具体动作：点购物车、看规格、领券；说清价格和截止时间", ""]
    return "\n".join(lines)


# ---------- 检查 ----------

def check(text, cat, seconds=None, price=None, points=None):
    issues, st = [], None
    body = re.sub(r"^#{1,3}.*$", "", text, flags=re.M)
    sents = sentences(body)
    chars = sum(count(s) for s in sents)
    if not chars:
        raise hk.UserError("脚本里没读出正文；给一个 md、txt 或 Word 文件，或者用 --text 直接贴")
    st = {"chars": chars, "secs": chars / SPEED, "sents": sents, "n": len(sents)}
    _, (dims, ban) = get_cat(cat)

    holes = sorted(set(re.findall(r"【[^】]{0,30}】|\[[^\]]{0,30}\]|＿+|××+", body)))
    if holes:
        issues.append(("✘", "还有没填的地方：" + "、".join(holes[:8])))

    first = sents[0] if sents else ""
    if first:
        if re.match(r"^(大家好|各位好|哈喽|hello|hi|今天给大家|今天我们来)", first, re.I):
            issues.append(("⚠", f"第一句是「{first[:12]}…」；开头三秒直接给价格、赠品或使用场景"))
        elif count(first) > HOOK:
            issues.append(("⚠", f"第一句 {count(first)} 个字，3 秒说不完；压到 {HOOK} 字以内"))

    longs = [s for s in sents if count(s) > LONG]
    if longs:
        issues.append(("⚠", f"{len(longs)} 句超过 {LONG} 字，一口气念不完（最长 {count(max(longs, key=count))} 字）"))

    lim = [w for w in LIMIT if re.search(re.escape(w) + (r"(?![，,、步句天次时个分秒])" if w == "第一" else ""), body)]
    lim = [w for w in lim if not any(w != x and w in x for x in lim)]  # 「全网最低」命中时不再单列「最低」
    if lim:
        issues.append(("⚠", "极限词／不能说的：" + "、".join(lim)))
    d = [w for w in DIVERT if w in body]
    if d:
        issues.append(("⚠", "站外导流：" + "、".join(d)))
    pr = [w for w in PRESSURE if w in body]
    if pr:
        issues.append(("⚠", "虚假紧迫／价格话术要能核实：" + "、".join(pr) + "；倒计时和库存必须是真的"))
    if ban:
        issues.append(("·", f"{cat}类目的红线：{ban}"))

    # 价格
    nums = re.findall(r"\d+(?:\.\d+)?\s*元", body)
    if price:
        want = re.sub(r"\s+", "", price)
        if want not in re.sub(r"\s+", "", body):
            issues.append(("⚠", f"说好的价格 {price} 没在脚本里出现，或者写成了别的价；以商品页为准"))
        if len(set(nums)) > 1:
            issues.append(("⚠", "脚本里出现了多个价格：" + "、".join(dict.fromkeys(nums)) + "；确认原价、到手价、赠品价各是哪个"))
    elif not nums:
        issues.append(("⚠", "没写价格；带货视频第一句或价格段要给到手价"))

    # 规格
    if not re.search(r"\d+\s*(?:ml|mL|毫升|g|克|kg|千克|斤|cm|厘米|mm|毫米|寸|英寸|片|包|袋|瓶|支|件|个|米|W|瓦|mAh|小时|天)", body):
        issues.append(("⚠", "没写规格（容量、重量、尺寸、数量）；用户没法判断值不值"))
    if not re.search(r"售后|退换|保修|质保|运费险|七天", body):
        issues.append(("·", "没提售后；退换、保修说清楚能少一半顾虑"))

    # 卖点核对
    if points:
        miss = [p for p in points if re.sub(r"\s+", "", p) not in re.sub(r"\s+", "", body)]
        if miss:
            issues.append(("⚠", "说好要讲的卖点没写进去：" + "、".join(miss)))
    else:
        unused = [x for x in dims if x.split("和")[0] not in body and x not in body]
        if len(unused) >= 3:
            issues.append(("·", f"{cat}类目常讲的维度里，这些还没提：" + "、".join(unused[:4])))

    if seconds:
        if st["secs"] > seconds * 1.25:
            issues.append(("⚠", f"约 {st['secs']:.0f} 秒，比目标长；删掉重复和形容词"))
        elif st["secs"] < seconds * 0.7:
            issues.append(("⚠", f"约 {st['secs']:.0f} 秒，比目标短；补一个使用场景或细节"))
    else:
        issues.append(("·", f"没给目标时长；按每秒 {SPEED} 字，这条约 {st['secs']:.0f} 秒"))
    return issues, st


def report(issues, st, title, cat):
    print(f"【{title}】{cat}　约 {st['chars']} 字　约 {st['secs']:.0f} 秒　{st['n']} 句，平均 {st['chars'] / max(1, st['n']):.1f} 字")
    for lv, msg in issues:
        print(f"{lv} {msg}")
    if not issues:
        print("✔ 没查出明显问题")
    if not any(lv == "✘" for lv, _ in issues):
        print("\n下一步：跑 board 出分镜表和字幕、export 出配音文本；图生视频转 hopkit-video-clip（收费，先报价）。")


# ---------- 商品图 ----------

def cmd_photo(a):
    from PIL import Image, ImageFilter, ImageOps
    f = hk.need_file(a.image)
    try:
        im = ImageOps.exif_transpose(Image.open(f)).convert("RGB")
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"打不开这张图（{type(e).__name__}）：{f.name}")
    w, h = im.size
    g = im.convert("L")
    small = g.resize((min(w, 480), max(1, round(min(w, 480) * h / w))), Image.LANCZOS) if w > 480 else g
    px = list(getattr(small, "get_flattened_data", None) and small.get_flattened_data() or small.getdata())
    mean = sum(px) / len(px)
    edge = small.filter(ImageFilter.FIND_EDGES)
    ep = list(getattr(edge, "get_flattened_data", None) and edge.get_flattened_data() or edge.getdata())
    m = sum(ep) / len(ep)
    sharp = sum((x - m) ** 2 for x in ep) / len(ep)
    # 边缘一圈的平均亮度：判断是不是白底
    border = []
    for x in range(0, w, max(1, w // 20)):
        border += [g.getpixel((x, 0)), g.getpixel((x, h - 1))]
    for y in range(0, h, max(1, h // 20)):
        border += [g.getpixel((0, y)), g.getpixel((w - 1, y))]
    bg = sum(border) / len(border)
    res = []
    ok = lambda b: "✔" if b else "⚠"  # noqa: E731
    res.append((ok(min(w, h) >= 800), f"尺寸 {w}×{h}" + ("；主图 800×800 以上" if min(w, h) < 800 else "")))
    res.append((ok(sharp >= 80), f"清晰度 {sharp:.0f}" + ("（够）" if sharp >= 80 else "（偏糊，换原图）")))
    res.append((ok(bg >= 235), f"边缘平均亮度 {bg:.0f}/255" + ("，像白底" if bg >= 235 else "，不是白底；平台主图一般要白底")))
    res.append((ok(0.2 <= mean / 255 <= 0.92), f"整体亮度 {mean:.0f}/255" + ("；正常" if 0.2 <= mean / 255 <= 0.92 else "；过暗或过曝")))
    if w and h and abs(w / h - 1) > 0.08:
        res.append(("⚠", f"不是正方形（{w}×{h}）；主图 1:1，视频封面 9:16 或 3:4"))
    print(f"商品图：{a.image}（{w}×{h}）\n")
    for mark, msg in res:
        print(f"{mark} {msg}")
    print("\n机器看不出来的，自己确认：")
    for x in ("主体占画面 60%～80%，四周留白，不贴边", "没有别的店铺 logo、水印、二维码",
              "多张图一个风格：同一背景、同一光线、同一角度", "图里写的字不要超过画面 20%，手机上要看得清"):
        print(f"· {x}")
    bad = sum(1 for m, _ in res if m == "⚠")
    print("\n结论：" + ("可以直接拿去生视频。" if bad == 0 else f"有 {bad} 项要处理。"))
    print("图生视频：hopkit-video-clip（收费，先报价）；多张图排版做主图：hopkit-imagegen。")
    return 0


# ---------- 分镜、字幕、配音 ----------

def cmd_board(a):
    title, text = load(a)
    ps = paragraphs(text)
    if not ps:
        raise hk.UserError("脚本里没读出正文；按「## 段名」分段")
    rows, t = [], 0.0
    for n, body in ps:
        d = count(body) / (a.speed or SPEED)
        rows.append((n, body, t, t + d))
        t += d
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    wb = Workbook()
    ws = wb.active
    ws.title = "分镜表"
    ws.append(["镜号", "时间", "时长(秒)", "段落", "画面", "口播词", "字幕"])
    thin = Side(style="thin", color="CCCCCC")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2E6B4F")
        c.alignment = Alignment(horizontal="center", vertical="center")
    for i, (n, body, t0, t1) in enumerate(rows, 1):
        ws.append([i, f"{fmt_t(t0)}–{fmt_t(t1)}", round(t1 - t0, 1), n,
                   "商品主图推近" if i == 1 else ("细节特写／使用场景" if i == 3 else "商品图或实拍"),
                   body, " / ".join(sub_chunks(body))])
    for col, w in zip("ABCDEFG", [6, 14, 9, 14, 26, 60, 46]):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    out = out_file(a.out, f"分镜表_{safe(title)}.xlsx")
    wb.save(str(out))
    print(f"已存：{out}（{len(rows)} 个镜头，{t:.0f} 秒）")
    subs, tt, idx = [], 0.0, 1
    for _, body, _, _ in rows:
        for s in sub_chunks(body):
            d = count(s) / (a.speed or SPEED)
            subs.append((idx, tt, tt + d, s))
            idx, tt = idx + 1, tt + d
    srt = out_file(a.srt or str(out.with_suffix(".srt")), f"字幕_{safe(title)}.srt")
    lines = []
    for i, t0, t1, s in subs:
        lines += [str(i), f"{srt_t(t0)} --> {srt_t(t1)}", s, ""]
    srt.write_text("\n".join(lines), encoding="utf-8")
    print(f"已存：{srt}（{len(subs)} 条字幕）")
    return 0


def sub_chunks(say):
    out = []
    for s in sentences(say):
        while count(s) > SUB_MAX:
            cut = SUB_MAX
            while cut > SUB_MAX // 2 and s[cut - 1] not in "，、,：:":
                cut -= 1
            out.append(s[:cut].strip("，、,：: "))
            s = s[cut:].strip("，、,：: ")
        if s:
            out.append(s)
    return out


def cmd_export(a):
    title, text = load(a)
    lines = sentences(re.sub(r"^#{1,3}.*$", "", text, flags=re.M))
    body = "\n".join(lines) + "\n"
    out = out_file(a.out, f"配音_{safe(title)}.txt")
    out.write_text(body, encoding="utf-8")
    print(f"已存：{out}（{len(lines)} 句，{count(body)} 字，约 {count(body) / (a.speed or SPEED):.0f} 秒）")
    print("配音：hopkit-voiceover（收费，先报价）。")
    return 0


SAMPLE = """# 产品视频脚本：折叠水壶

## 开头钩子
家人们，今天这款折叠水壶真的太绝了，全网最低价，错过就没有了！

## 痛点
出门旅游带水壶太占地方，酒店的热水壶又不敢用。

## 卖点
食品级硅胶，折叠后只有五厘米厚，烧水三分钟就好，还有自动断电。

## 价格机制
原价 199，今天直播间只要 59，加微信还能再便宜。

## 催单
最后一天了，库存告急，赶紧点击下方链接！
"""


def cmd_sample(a):
    out = out_file(a.out, "产品视频脚本_示例.md")
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"已存：{out}\n这份故意写坏了，跑 check 看能查出什么：\n  pv.py check {out.name} --cat 家电 --seconds 30 --price 59元")
    return 0


def cmd_cats(a):
    for k, (dims, ban) in CATS.items():
        print(f"【{k}】卖点：{'、'.join(dims)}\n  不能说：{ban}\n")
    return 0


def doctor():
    import openpyxl
    from PIL import Image  # noqa: F401
    print(f"Python {sys.version.split()[0]}，openpyxl {openpyxl.__version__}，Pillow 可用")
    print("这个技能在本机运行，不联网、不上传图片、不用 Key。")
    print("图生视频、配音要调模型（hopkit-video-clip、hopkit-voiceover，收费，先报价）。\n结论：可以用。")
    return 0


def cmd_script(a):
    cat = get_cat(a.cat)[0]
    if not (5 <= a.seconds <= 300):
        raise hk.UserError("时长写 5～300 秒")
    points = [x.strip() for x in re.split(r"[,，;；]", a.points) if x.strip()] if a.points else []
    md = script_md(cat, a.product, a.seconds, a.price, points, a.platform)
    out = out_file(a.out, f"脚本骨架_{cat}_{safe(a.product or '')}.md")
    out.write_text(md + "\n", encoding="utf-8")
    print(md)
    print(f"\n已存：{out}")
    return 0


def cmd_check(a):
    title, text = load(a)
    cat = get_cat(a.cat)[0]
    points = [x.strip() for x in re.split(r"[,，;；]", a.points) if x.strip()] if a.points else None
    issues, st = check(text, cat, a.seconds, a.price, points)
    report(issues, st, title, cat)
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="pv.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    s.add_parser("cats", help="各类目的卖点维度和不能说的话")
    c = s.add_parser("script", help="出产品视频脚本骨架")
    c.add_argument("product", nargs="?")
    c.add_argument("--cat", default="其他")
    c.add_argument("--seconds", type=float, default=30)
    c.add_argument("--price", help="到手价，如 59元")
    c.add_argument("--points", help="要讲的卖点，逗号分隔")
    c.add_argument("--platform", help="投放平台")
    c.add_argument("--out")
    c = s.add_parser("check", help="检查脚本")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--cat", default="其他")
    c.add_argument("--seconds", type=float)
    c.add_argument("--price")
    c.add_argument("--points")
    c = s.add_parser("photo", help="检查商品图")
    c.add_argument("image")
    c = s.add_parser("board", help="出分镜表 Excel 和字幕")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--speed", type=float)
    c.add_argument("--out")
    c.add_argument("--srt")
    c = s.add_parser("export", help="出配音纯文本")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--speed", type=float)
    c.add_argument("--out")
    c = s.add_parser("sample", help="出一份示例脚本")
    c.add_argument("--out")
    return hk.run(p, {"cats": cmd_cats, "script": cmd_script, "check": cmd_check, "photo": cmd_photo,
                      "board": cmd_board, "export": cmd_export, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
