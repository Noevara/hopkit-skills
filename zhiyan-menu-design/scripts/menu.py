"""菜单设计·价目表：把菜品 / 项目和价格（文字或 Excel）排成好看的菜单图，手机竖图发微信、A5 / A4 / A3 打印、
多页合成 PDF；多规格（中杯 / 大杯、小份 / 大份）自动排成几列价格；核对明码标价：缺价格、同名不同价、大杯比小杯便宜、
价格离谱、按斤卖没写单位、广告法用语和功效说法；新旧两版价目表比对涨价降价。本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import re
import statistics
import sys
from pathlib import Path

import hk_route as hk
import menu_draw as D

PRICE = re.compile(r"^(?:¥|￥)?(\d+(?:\.\d{1,2})?)(?:元)?(起)?(?:/([^\s/]{1,3}))?$|^(时价|面议|赠送|免费|-|—)$")
BAD_WORDS = ["最好", "最佳", "最便宜", "最低价", "第一", "NO.1", "No.1", "顶级", "极品", "国家级", "世界级", "全网最",
             "独家", "唯一", "首选", "史上", "绝无仅有", "万能", "祖传秘方", "特供", "专供", "100%", "百分百"]
CURE = ["降血压", "降血糖", "降血脂", "治病", "治疗", "抗癌", "防癌", "壮阳", "补肾", "排毒", "减肥", "瘦身", "美白祛斑",
        "增强免疫", "包治", "根治", "药到病除", "延年益寿"]
SAMPLES = {
    "餐馆": """# 老街小馆
> 家常菜 · 营业时间 10:30–21:30
## 招牌菜
宫保鸡丁 38 #招牌 #微辣 // 鸡腿肉、花生米，酸甜微辣
水煮鱼 68 #辣 // 现杀草鱼片，一份约 2 斤
红烧肉 48 #招牌 // 五花肉慢炖两小时
清蒸鲈鱼 时价 // 按条现称
## 家常小炒
酸辣土豆丝 18 #微辣
番茄炒蛋 22
蒜蓉西兰花 22
干煸四季豆 26 #微辣
麻婆豆腐 22 #辣
## 主食 | 小份 | 大份
米饭 2 5
蛋炒饭 12 18
手工水饺 18 28 // 猪肉白菜，小份 12 个、大份 20 个
## 汤
紫菜蛋花汤 12
酸辣汤 15 #微辣
---
扫码点餐 · 包间可预订
价格含税，请以收银为准
""",
    "奶茶": """# 柚见茶事
> 鲜果茶 · 现煮奶茶
## 招牌奶茶 | 中杯 | 大杯
珍珠奶茶 12 15 #招牌
芋泥波波奶茶 15 18
黑糖鹿丸鲜奶 16 19 #新品
杨枝甘露 18 22
## 鲜果茶 | 中杯 | 大杯
满杯百香果 12 15
柠檬绿茶 10 13
多肉葡萄 18 22 #人气
草莓芝士 19 23 #售罄
## 小料
珍珠 2
椰果 2
芋泥 4
芝士奶盖 5
---
甜度：全糖 / 七分 / 五分 / 三分 / 不另外加糖
冰度：正常冰 / 少冰 / 去冰 / 常温 / 热
""",
    "美甲": """# 小雅美甲美睫
> 一人一消毒 · 预约电话 138 0000 0000
## 美甲
纯色美甲 88/次
猫眼美甲 128/次 #人气
法式美甲 138/次
延长甲 168起/次 // 按长度和款式
卸甲 30/次
## 美睫
自然款嫁接 168/次
浓密款嫁接 198/次
补睫 88/次 // 两周内
## 手足护理
手部护理 68/次
足部护理 98/次
---
会员卡充值以店内公示为准
""",
    "理发": """# 剪艺造型
> 营业时间 9:30–21:00
## 剪发 | 设计师 | 总监
男士剪发 38 68
女士剪发 58 98
儿童剪发 28 38 // 12 岁以下
## 烫染
烫发 198起 // 按长度和药水
染发 168起
护理 98
## 其他
洗吹 25
造型 50
---
明码标价，不强制办卡
""",
}


def parse_price(tok):
    m = PRICE.match(tok)
    if not m:
        return None
    if m[4]:
        return {"show": m[4], "v": None, "unit": "", "from": False}
    v = float(m[1])
    show = (f"{v:g}" if v != int(v) else str(int(v))) + ("起" if m[2] else "")
    return {"show": show, "v": v, "unit": m[3] or "", "from": bool(m[2])}


def parse_item(line, n_specs):
    desc = ""
    if "//" in line:
        line, desc = line.split("//", 1)
    tags = re.findall(r"[#＃]([^\s#＃]+)", line)
    line = re.sub(r"[#＃][^\s#＃]+", " ", line)
    toks = line.split()
    prices = []
    while toks and parse_price(toks[-1]) is not None:
        prices.insert(0, parse_price(toks.pop()))
    if not toks:
        raise hk.UserError(f"这一行没有品名：{line.strip()}")
    return {"name": " ".join(toks), "prices": prices, "tags": tags, "desc": desc.strip()}


def read_text_menu(t):
    info = {"name": "", "sub": "", "foot": []}
    cats, cur, in_foot = [], None, False
    for ln_no, raw in enumerate(t.splitlines(), 1):
        s = raw.strip()
        if not s:
            continue
        if in_foot:
            info["foot"].append(s)
            continue
        if re.fullmatch(r"-{3,}", s):
            in_foot = True
            continue
        if s.startswith("## ") or s == "##":
            parts = [x.strip() for x in s[2:].split("|")]
            cur = {"name": parts[0], "specs": [p for p in parts[1:] if p], "items": []}
            cats.append(cur)
            continue
        if s.startswith("# "):
            info["name"] = s[2:].strip()
            continue
        if s.startswith(">"):
            info["sub"] = (info["sub"] + " " + s[1:].strip()).strip()
            continue
        if cur is None:
            cur = {"name": "", "specs": [], "items": []}
            cats.append(cur)
        it = parse_item(re.sub(r"^[-*·•]\s*", "", s), len(cur["specs"]))
        it["line"] = ln_no
        cur["items"].append(it)
    return info, cats


def read_book(f):
    if f.suffix.lower() in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        ws = load_workbook(f, read_only=True, data_only=True).worksheets[0]
        rows = [[("" if v is None else str(v).strip()) for v in r] for r in ws.iter_rows(values_only=True)]
    else:
        import csv
        import io
        rows = list(csv.reader(io.StringIO(hk.read_text(f))))
    rows = [r for r in rows if any(x.strip() for x in r)]
    if not rows:
        raise hk.UserError("表是空的")
    head = [h.strip() for h in rows[0]]

    def idx(*names):
        for i, h in enumerate(head):
            if any(n == h or n in h for n in names):
                return i
        return None
    i_cat, i_name = idx("分类", "类别", "类目"), idx("品名", "菜名", "名称", "项目", "商品", "名字")
    i_unit, i_tag, i_desc = idx("单位"), idx("标签", "标记"), idx("说明", "描述", "备注")
    if i_name is None:
        raise hk.UserError("第一行要有表头，至少有「品名」（或 菜名、项目）和「价格」两列；多规格就写成「中杯」「大杯」两列")
    used = {i for i in (i_cat, i_name, i_unit, i_tag, i_desc) if i is not None}
    pcols = [i for i, h in enumerate(head) if i not in used and h]
    if not pcols:
        raise hk.UserError("没找到价格列：表头写「价格」，或者每个规格一列（中杯、大杯）")
    specs = [] if len(pcols) == 1 and re.search(r"价|售价|金额", head[pcols[0]]) else [head[i] for i in pcols]
    cats, by = [], {}
    for k, r in enumerate(rows[1:], 2):
        r = r + [""] * (len(head) - len(r))
        name = r[i_name].strip()
        if not name:
            continue
        cn = r[i_cat].strip() if i_cat is not None else ""
        if cn not in by:
            by[cn] = {"name": cn, "specs": specs, "items": []}
            cats.append(by[cn])
        ps = []
        for i in pcols:
            v = r[i].strip()
            if v == "":
                ps.append({"show": "", "v": None, "unit": "", "from": False})
                continue
            p = parse_price(v.replace(" ", ""))
            if p is None:
                raise hk.UserError(f"第 {k} 行「{name}」的价格「{v}」看不懂：写数字，或 时价、38起、88/次")
            ps.append(p)
        while ps and not ps[-1]["show"]:
            ps.pop()
        unit = r[i_unit].strip() if i_unit is not None else ""
        if unit:
            for p in ps:
                p["unit"] = p["unit"] or unit
        tags = [x for x in re.split(r"[\s,，、#＃/]+", r[i_tag]) if x] if i_tag is not None else []
        cats[-1 if by[cn] is cats[-1] else cats.index(by[cn])]["items"].append(
            {"name": name, "prices": ps, "tags": tags, "desc": r[i_desc].strip() if i_desc is not None else "", "line": k})
    return {"name": "", "sub": "", "foot": []}, cats


def load(src):
    f = hk.need_file(src, ".txt", ".md", ".csv", ".xlsx", ".xlsm")
    if f.suffix.lower() in (".txt", ".md"):
        info, cats = read_text_menu(hk.read_text(f))
    else:
        info, cats = read_book(f)
    cats = [c for c in cats if c["items"]]
    if not cats:
        raise hk.UserError("没读到菜品：一行一个「品名 价格」，分类写成「## 分类」")
    return info, cats


def finish(cats):
    """价格变成显示用的字符串，单位放到 item 上"""
    for c in cats:
        for it in c["items"]:
            ps = it["prices"]
            units = {p["unit"] for p in ps if p["unit"]}
            it["unit"] = units.pop() if len(units) == 1 and len(ps) == 1 else ""
            it["prices"] = [p["show"] + (("/" + p["unit"]) if p["unit"] and not it["unit"] else "") for p in ps]
    return cats


def cmd_make(a):
    info, cats = load(a.file)
    if a.name:
        info["name"] = a.name
    if a.sub:
        info["sub"] = a.sub
    if a.foot:
        info["foot"] = a.foot
    if a.logo:
        info["logo"] = str(hk.need_file(a.logo, ".png", ".jpg", ".jpeg", ".webp"))
    if a.style not in D.STYLES:
        raise hk.UserError(f"没有「{a.style}」这个样式，有：{'、'.join(D.STYLES)}")
    issues = check(cats)
    finish(cats)
    imgs, dpi, ncols, s = D.render(cats, info, a.size, a.style, a.cols, a.landscape, a.font)
    stem = info["name"] or Path(a.file).stem
    out = Path(a.out).expanduser() if a.out else Path(f"{stem}-菜单-{a.size}.png")
    if out.suffix.lower() == ".pdf":
        out = hk.new_path(out)
        D.pdf(imgs, out, dpi)
        print(f"做好了：{out}（{len(imgs)} 页）")
    elif len(imgs) == 1:
        out = hk.new_path(out.with_suffix(".png"))
        imgs[0].save(out, dpi=(dpi, dpi))
        print(f"做好了：{out}")
    else:
        out = hk.new_path(out.with_suffix(".png"))
        paths = []
        for i, im in enumerate(imgs, 1):
            p = hk.new_path(out.with_name(f"{out.stem}-第{i}页.png"))
            im.save(p, dpi=(dpi, dpi))
            paths.append(p)
        pp = hk.new_path(out.with_suffix(".pdf"))
        D.pdf(imgs, pp, dpi)
        print(f"一页放不下，拆成 {len(imgs)} 页：" + "、".join(str(p) for p in paths) + f"；合在一起的 PDF：{pp}")
    W, H = imgs[0].size
    n = sum(len(c["items"]) for c in cats)
    print(f"{len(cats)} 个分类、{n} 项，样式 {a.style}，{a.size}（{W}×{H} 像素" +
          (f"，打印 {W / dpi * 2.54:.1f}×{H / dpi * 2.54:.1f} 厘米" if a.size != "手机" else "，适合微信发送") +
          f"），{ncols} 栏" + (f"，品名字号约 {14 * s * (1.15 if a.size == 'A3' else 1):.0f} 磅" if a.size != "手机" else ""))
    if a.size != "手机" and s < .9 and a.size != "A3":
        print("注意：字偏小（不到 12 磅），贴墙上远看可能看不清；换大一号纸（--size A3）、横版（--landscape）或分两张做")
    bad = [x for x in issues if x[0] == "✘"]
    if issues:
        print(f"核对：{len(bad)} 个要改、{len(issues) - len(bad)} 个提醒（{'、'.join(x[1] for x in issues[:3])}…），跑 check 看全部")
    return 0


def check(cats):
    out = []
    seen = {}
    for c in cats:
        nsp = len(c["specs"])
        vals = [p["v"] for it in c["items"] for p in it["prices"][:1] if p["v"]]
        med = statistics.median(vals) if len(vals) >= 4 else None
        for it in c["items"]:
            where = f"「{it['name']}」" + (f"（{c['name']}）" if c["name"] else "")
            ps = it["prices"]
            if not ps or not any(p["show"] for p in ps):
                out.append(("✘", f"{where}没写价格", "明码标价要每项都有价格，按重量卖写单价和单位，时价写「时价」并在店内公示当日价"))
                continue
            if nsp and len(ps) > nsp:
                out.append(("✘", f"{where}写了 {len(ps)} 个价格，这个分类只有 {nsp} 个规格（{'、'.join(c['specs'])}）", ""))
            if nsp >= 2 and len(ps) == 1:
                out.append(("提醒", f"{where}只有「{c['specs'][0]}」的价格", "其他规格不卖的话没关系"))
            vs = [p["v"] for p in ps if p["v"] is not None]
            if nsp >= 2 and len(vs) >= 2 and any(b < a for a, b in zip(vs, vs[1:])):
                out.append(("✘", f"{where}后面的规格比前面便宜：" + " / ".join(p["show"] for p in ps),
                            f"规格顺序是 {'、'.join(c['specs'])}，看看是不是写反了"))
            for p in ps:
                if p["v"] == 0:
                    out.append(("提醒", f"{where}价格是 0", "赠送的写「赠送」或「免费」"))
                if p["v"] and round(p["v"] * 100) % 10:
                    out.append(("提醒", f"{where}价格 {p['show']} 精确到分", "一般写到角或元"))
                if p["show"] == "时价":
                    out.append(("提醒", f"{where}是时价", "店内要公示当天的价格和计价单位（每斤 / 每条）"))
            if med and vs and (vs[0] > med * 6 or vs[0] < med / 6):
                out.append(("提醒", f"{where}{vs[0]:g} 元，同类中间价 {med:g} 元", "看看是不是多写或少写了一位"))
            if re.search(r"按斤|称重|一斤|每斤|按两", it["desc"] + it["name"]) and not any(p["unit"] for p in ps):
                out.append(("✘", f"{where}按重量卖，但价格没写单位", "写成「88/斤」或「88/500克」"))
            key = re.sub(r"\s+", "", it["name"])
            if key in seen and seen[key][1] != [p["show"] for p in ps] and seen[key][0] == c["name"]:
                out.append(("✘", f"{where}出现两次，价格不一样：{'/'.join(seen[key][1])} 和 {'/'.join(p['show'] for p in ps)}", ""))
            elif key in seen and seen[key][1] == [p["show"] for p in ps] and seen[key][0] == c["name"]:
                out.append(("提醒", f"{where}重复写了两次", ""))
            seen.setdefault(key, (c["name"], [p["show"] for p in ps]))
            text = it["name"] + " " + it["desc"] + " " + " ".join(it["tags"])
            for w in BAD_WORDS:
                if w.lower() in text.lower():
                    out.append(("✘", f"{where}用了「{w}」", "广告法不让用绝对化用语，改成具体说法（如「店里卖得多」）"))
            for w in CURE:
                if w in text:
                    out.append(("✘", f"{where}写了「{w}」", "普通食品和服务不能说治病、保健功效"))
    return out


def cmd_check(a):
    info, cats = load(a.file)
    n = sum(len(c["items"]) for c in cats)
    issues = check(cats)
    print(f"{len(cats)} 个分类、{n} 项。")
    for c in cats:
        vs = [p["v"] for it in c["items"] for p in it["prices"][:1] if p["v"]]
        if vs:
            print(f"  {c['name'] or '（不分类）'}：{len(c['items'])} 项，{min(vs):g}～{max(vs):g} 元" +
                  (f"，规格 {'、'.join(c['specs'])}" if c["specs"] else ""))
    if not issues:
        print("没发现问题：每项都有价格，规格顺序、单位、用语都没问题。")
        return 0
    bad = [x for x in issues if x[0] == "✘"]
    for lv, msg, tip in issues:
        print(f"{lv} {msg}" + (f"：{tip}" if tip else ""))
    print(f"\n{len(bad)} 个要改，{len(issues) - len(bad)} 个提醒。")
    return 1 if bad else 0


def flat(cats):
    out = {}
    for c in cats:
        for it in c["items"]:
            ps = it["prices"]
            labels = c["specs"] if len(c["specs"]) >= len(ps) else [""] * len(ps)
            for lab, p in zip(labels or [""], ps):
                out[(re.sub(r"\s+", "", it["name"]), lab)] = p
    return out


def cmd_diff(a):
    _, old = load(a.old)
    _, new = load(a.new)
    fo, fn = flat(old), flat(new)
    up, down, add, gone, other = [], [], [], [], []
    for k, p in fn.items():
        name = k[0] + (f"（{k[1]}）" if k[1] else "")
        if k not in fo:
            add.append(f"{name} {p['show']}")
            continue
        q = fo[k]
        if q["show"] == p["show"] and q["unit"] == p["unit"]:
            continue
        if q["v"] and p["v"] and q["unit"] == p["unit"]:
            d = p["v"] - q["v"]
            (up if d > 0 else down).append((abs(d) / q["v"], f"{name} {q['show']} → {p['show']}（{'+' if d > 0 else '-'}{abs(d):g} 元，"
                                                              f"{'+' if d > 0 else '-'}{abs(d) / q['v']:.0%}）"))
        else:
            other.append(f"{name} {q['show']}{'/' + q['unit'] if q['unit'] else ''} → {p['show']}{'/' + p['unit'] if p['unit'] else ''}")
    for k, q in fo.items():
        if k not in fn:
            gone.append(k[0] + (f"（{k[1]}）" if k[1] else "") + f" {q['show']}")
    print(f"旧版 {len(fo)} 个价格，新版 {len(fn)} 个。")
    for title, xs in (("涨价", [x for _, x in sorted(up, reverse=True)]), ("降价", [x for _, x in sorted(down, reverse=True)]),
                      ("新加", add), ("去掉", gone), ("改了写法或单位", other)):
        if xs:
            print(f"{title} {len(xs)} 项：")
            for x in xs:
                print("  " + x)
    if not (up or down or add or gone or other):
        print("价格没有变化。")
    big = [x for r, x in up if r >= .2]
    if big:
        print(f"\n涨幅 20% 以上的 {len(big)} 项，调价前在店里公示，旧菜单、外卖平台、团购套餐的价格一起换掉。")
    return 0


def cmd_sample(a):
    kind = a.kind
    if kind not in SAMPLES:
        raise hk.UserError(f"示例有：{'、'.join(SAMPLES)}")
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path(f"{kind}菜单示例.{'xlsx' if a.xlsx else 'txt'}"))
    if a.xlsx:
        from openpyxl import Workbook
        from openpyxl.styles import Font
        info, cats = read_text_menu(SAMPLES[kind])
        specs = max((c["specs"] for c in cats), key=len)
        wb = Workbook()
        ws = wb.active
        ws.title = "价目表"
        head = ["分类", "品名"] + (specs or ["价格"]) + ["单位", "标签", "说明"]
        ws.append(head)
        for c in cats:
            for it in c["items"]:
                ps = [p["show"] for p in it["prices"]] + [""] * (max(1, len(specs)) - len(it["prices"]))
                units = {p["unit"] for p in it["prices"] if p["unit"]}
                ws.append([c["name"], it["name"]] + ps + [units.pop() if units else "", " ".join(it["tags"]), it["desc"]])
        for cell in ws[1]:
            cell.font = Font(bold=True)
        for col, w in zip("ABCDEFGH", (12, 18, 10, 10, 8, 12, 30, 10)):
            ws.column_dimensions[col].width = w
        wb.save(out)
        print(f"Excel 模板：{out}（同一张表里规格要一样；规格不同的分类用文字格式更方便）")
    else:
        out.write_text(SAMPLES[kind], encoding="utf-8")
        print(f"示例：{out}")
        print("格式：# 店名；> 副标题；## 分类 | 规格1 | 规格2；一行一项「品名 价格 #标签 // 说明」；--- 下面是页脚。")
    return 0


def cmd_styles(a):
    print("样式（--style）：")
    for k, v in D.STYLES.items():
        print(f"  {k}：底色 {v['bg']}，强调 {v['accent']}")
    print("尺寸（--size）：手机（宽 1080，高度按内容）、" + "、".join(f"{k} {w}×{h}" for k, (w, h, _) in D.SIZES.items() if h))
    print("标签：#招牌 #新品 #人气 #推荐 用强调色；#辣 #微辣 #麻辣 用红色；#售罄 #停售 灰色（价格也变灰）")
    return 0


def doctor():
    import PIL
    import openpyxl
    print(f"Python {sys.version.split()[0]}，Pillow {PIL.__version__}，openpyxl {openpyxl.__version__}")
    for kind in ("title", "sans", "bold"):
        try:
            print(f"{kind} 字体：{D.font_path(kind)[0]}")
        except hk.UserError as e:
            print(f"{kind} 字体：{e}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="menu.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("make", help="排成菜单图 / PDF")
    c.add_argument("file", help="菜单文字（.txt / .md）或表格（.xlsx / .csv）")
    c.add_argument("--name", help="店名（文字里有「# 店名」就不用写）")
    c.add_argument("--sub", help="副标题：地址、营业时间、电话")
    c.add_argument("--foot", nargs="+", help="页脚几行")
    c.add_argument("--style", default="简约白")
    c.add_argument("--size", default="手机", choices=tuple(D.SIZES))
    c.add_argument("--cols", type=int, choices=(1, 2, 3, 4), help="几栏，默认按项目数")
    c.add_argument("--landscape", action="store_true", help="横版（打印尺寸）")
    c.add_argument("--logo", help="店标图片")
    c.add_argument("--font", help="字体文件路径")
    c.add_argument("--out", help="文件名；写 .pdf 就出 PDF")
    c = s.add_parser("check", help="核对明码标价和用语")
    c.add_argument("file")
    c = s.add_parser("diff", help="新旧两版价目表比对")
    c.add_argument("old")
    c.add_argument("new")
    c = s.add_parser("sample", help="示例菜单（文字或 Excel 模板）")
    c.add_argument("kind", nargs="?", default="餐馆", help="、".join(SAMPLES))
    c.add_argument("--xlsx", action="store_true")
    c.add_argument("--out")
    s.add_parser("styles", help="样式、尺寸、标签")
    return hk.run(p, {"make": cmd_make, "check": cmd_check, "diff": cmd_diff, "sample": cmd_sample, "styles": cmd_styles}, argv)


if __name__ == "__main__":
    sys.exit(main())
