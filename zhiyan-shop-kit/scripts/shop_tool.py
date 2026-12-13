"""小商户工具：价目表、菜单图、优惠和毛利、节日日历、发出去的文字核对、海报文件夹。

  new 店名 [--dir 小店] [--csv]
        建 小店/店名/，放 店铺.md 和空的 价目表.xlsx（--csv 建 价目表.csv）
  menu [价目表.xlsx] [--shop 小店/店名] [--out 文件夹] [--no-image]
        核对价目表；没有 ✗ 就出 菜单.pdf（A4 打印）和 菜单-手机.png（菜多时分几张）
  check 文件.md [--shop 小店/店名] [--platform 团购] [--review 顾客的评价.txt]
        核对要发出去的文字：广告用语、价格和原价、好评返现、隐私、日期和星期、字数
  deal [--shop 小店/店名] [--rule 满50减10 …] [--items "牛肉面*2+卤蛋"] [--combo "A+B" --price 39 [--orig 52]] [--fee 8]
        优惠折下来几折、一单实付多少、套餐合计、每单毛利
  cal [--from 2026-11-09] [--to 2027-01-31]
        这段时间的节日、放假调休和周末（日期、星期几）
  poster --shop 小店/店名 --title 标题 [--time …] [--price …] [--orig …] [--point …] [--qr 图片]
        生成营销海报认得的海报文件夹（poster.md、资料.md），再交给营销海报出图
  doctor
        查依赖、浏览器、营销海报装没装（不联网）

退出码 0 正常（可能带 ⚠），2 有 ✗ 要改（价目表、文案、亏本、出图失败），3 顾客的话里有危险信号，1 输入写错。
价格、折扣、毛利、日期和星期都由脚本算；AI 只写文字，写完用 check 核对。
"""
from __future__ import annotations

import argparse
import datetime as dt
import html
import json
import os
import re
import shutil
import subprocess
import sys
from decimal import Decimal, InvalidOperation
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import shop_core as sc  # noqa: E402

UserError = sc.UserError


def today_of(a) -> dt.date:
    return parse_date(a.today, dt.date.today()) if getattr(a, "today", None) else dt.date.today()


def parse_date(s: str, today: dt.date) -> dt.date:
    t = (s or "").strip()
    m = re.fullmatch(r"(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?", t)
    if m:
        y, mo, d = (int(x) for x in m.groups())
    else:
        m = re.fullmatch(r"(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*[日号]?", t)
        if not m:
            raise UserError(f"日期「{s}」认不出来：写成 2026-11-09 或 11-09")
        y, (mo, d) = today.year, (int(x) for x in m.groups())
    try:
        return dt.date(y, mo, d)
    except ValueError:
        raise UserError(f"没有 {y} 年 {mo} 月 {d} 日这一天") from None


def dec(s: str | None, what: str) -> Decimal | None:
    if s in (None, ""):
        return None
    try:
        v = Decimal(str(s).replace("元", "").replace("%", "").strip())
    except InvalidOperation:
        raise UserError(f"{what}「{s}」不是数字") from None
    if v < 0:
        raise UserError(f"{what}不能是负数")
    return v


def read_text(p: str) -> str:
    f = Path(p).expanduser()
    if not f.is_file():
        raise UserError(f"找不到文件：{p}")
    raw = f.read_bytes()
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return raw.decode("utf-16")
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    raise UserError(f"{f.name} 的编码认不出来：另存为 UTF-8")


def shop_and_menu(shop_arg: str | None, menu_arg: str | None = None, need_menu: bool = False):
    """返回 (店铺文件夹或 None, 店铺信息, 价目表或 None)。"""
    folder = None
    if shop_arg or not menu_arg:
        try:
            folder = sc.resolve_shop(shop_arg)
        except UserError:
            if shop_arg or need_menu and not menu_arg:
                raise
    mp = Path(menu_arg).expanduser() if menu_arg else sc.find_menu(folder)
    if mp and not folder and (mp.parent / sc.SHOP_MD).is_file():
        folder = mp.parent.resolve()
    menu = sc.read_menu(mp) if mp else None
    if need_menu and menu is None:
        raise UserError("没找到价目表：在店铺文件夹里放 价目表.xlsx，或用 --menu 指定")
    return folder, sc.read_shop(folder), menu


def print_items(items) -> None:
    for lv, where, msg in items:
        print(f"  {lv} {where}　{msg}")


def find_node() -> str | None:
    return os.environ.get("ZHIYAN_NODE") or shutil.which("node")


# ---------------------------------------------------------------- doctor

def cmd_doctor(_a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    try:
        import openpyxl
        print(f"  ✓ openpyxl {openpyxl.__version__}（读写 价目表.xlsx）")
    except ImportError:
        ok = False
        print("  ✗ 缺 openpyxl（读写 价目表.xlsx）：重新运行一次 <运行> 会自动安装 requirements.txt 里的包")
    for mod in ("zy_life", "zy_privacy", "quote_check"):
        try:
            __import__(mod)
            print(f"  ✓ {mod}（文字核对）")
        except Exception as e:  # noqa: BLE001
            ok = False
            print(f"  ✗ {mod} 读不出来（{type(e).__name__}）：技能文件不全，重新安装技能")
    print(f"  {'✓' if sc.LAWS.is_file() else '✗'} 法条库")
    ok &= sc.LAWS.is_file()
    try:
        h = sc.holidays()
        print(f"  ✓ 节日表 {h['范围'][0]} ～ {h['范围'][1]}，{len(h['日子'])} 条")
    except Exception as e:  # noqa: BLE001
        ok = False
        print(f"  ✗ 节日表读不出来（{type(e).__name__}）")
    node = find_node()
    if not node:
        print("  ⚠ 没找到 node：菜单出不了图（价目表核对、文案核对、算钱都不受影响）")
    else:
        try:
            r = subprocess.run([node, str(HERE / "zy_render.mjs"), "doctor"], capture_output=True, text=True,
                               encoding="utf-8", errors="replace", timeout=30)
            b = json.loads(r.stdout or "{}").get("browser")
            print(f"  ✓ 浏览器 {Path(b).name}（出菜单图）" if b else
                  "  ⚠ 没找到 Chrome 或 Edge：菜单出不了图。Windows 自带 Edge；Mac 请装 Chrome 或 Edge")
        except Exception as e:  # noqa: BLE001
            print(f"  ⚠ 查浏览器没成功（{type(e).__name__}）：出菜单图时再看")
    sp = sc.find_social_poster()
    print(f"  ✓ 营销海报（出海报）" if sp else
          "  ⚠ 没装营销海报：要出店铺海报，先到技能库安装「营销海报」技能；其他功能不受影响")
    print("全部就绪" if ok else "有缺的，见上面的 ✗")
    return 0 if ok else 1


# ---------------------------------------------------------------- new

def cmd_new(a) -> int:
    name = a.name.strip()
    if not name or len(name) > 30 or re.search(r'[\\/:*?"<>|]', name) or name in (".", ".."):
        raise UserError("店名要是 1～30 个字，不能有 \\ / : * ? \" < > |")
    folder = Path(a.dir).expanduser() / name
    folder.mkdir(parents=True, exist_ok=True)
    made = []
    md = folder / sc.SHOP_MD
    if md.exists():
        print(f"已经有 {md}，没有改动")
    else:
        md.write_text(sc.SHOP_TEMPLATE.format(name=name), encoding="utf-8")
        made.append(md)
    menu_name = sc.MENU_NAMES[1] if a.csv else sc.MENU_NAMES[0]
    if sc.find_menu(folder):
        print(f"已经有 {sc.find_menu(folder)}，没有改动")
    else:
        (sc.write_menu_csv if a.csv else sc.write_menu_template)(folder / menu_name)
        made.append(folder / menu_name)
    for f in made:
        print(f"建好了：{f}")
    print(f"下一步：填 店铺.md（【待填写】那几项）和 {menu_name}，填好后运行 menu 核对价目表。")
    return 0


# ---------------------------------------------------------------- menu

def menu_html(menu: sc.Menu, shop: dict, mode: str, stem: str, today: dt.date) -> str:
    e = html.escape
    cats: dict[str, list[sc.Item]] = {}
    for it in menu.items:
        cats.setdefault(it.cat or "其他", []).append(it)
    secs = []
    for cat, its in cats.items():
        rows = []
        for it in its:
            tags = "".join(f"<span class='tg{' hot' if t in ('招牌', '新品') else ''}'>{e(t)}</span>" for t in it.tags)
            if it.price is not None:
                pr = f"{sc.money(it.price)}<small>元</small>"
            else:
                pr = e(it.price_raw)
            orig = f"<span class='orig'>{sc.money(it.orig)}元</span>" if it.orig is not None and it.price is not None and it.orig > it.price else ""
            note = f"<div class='note'>{e(it.note)}</div>" if it.note else ""
            rows.append(f"<div class='it{' out' if it.sold_out else ''}'><div class='row'><span class='nm'>{e(it.name)}{tags}</span>"
                        f"<span class='unit'>{e(it.unit)}</span><span class='dots'></span>{orig}<span class='pr'>{pr}</span></div>{note}</div>")
        secs.append(f"<div class='sec'><h2>{e(cat)}</h2>{''.join(rows)}</div>")
    foot = [x for x in (shop.get("地址"), f"营业时间 {shop['营业时间']}" if shop.get("营业时间") else "",
                        f"电话 {shop['电话']}" if shop.get("电话") else "") if x]
    foot.append(f"价格单位：元　{today.year} 年 {today.month} 月 {today.day} 日更新")
    title = shop.get("店名") or "价目表"
    kind = "<div class='kind'>价目表</div>" if shop.get("店名") else ""
    vals = {"title": e(title), "mode": mode, "kind": kind, "body": "".join(secs),
            "footer": "<br>".join(e(x) for x in foot), "stem": stem}
    tpl = (sc.ASSETS / "menu.html").read_text(encoding="utf-8")
    return re.sub(r"\{\{(\w+)\}\}", lambda m: vals.get(m.group(1), m.group(0)), tpl)


def render(job_pages: list[dict], work: Path) -> tuple[list[str], list[str], str | None]:
    """返回 (生成的文件, 提醒, 失败原因)。"""
    node = find_node()
    if not node:
        return [], [], "找不到 node"
    job = work / "_render-job.json"
    job.write_text(json.dumps({"pages": job_pages}, ensure_ascii=False), encoding="utf-8")
    try:
        r = subprocess.run([node, str(HERE / "zy_render.mjs"), "render", str(job)], capture_output=True, text=True,
                           encoding="utf-8", errors="replace", timeout=240)
    except (OSError, subprocess.TimeoutExpired) as ex:
        return [], [], str(ex)
    finally:
        job.unlink(missing_ok=True)
    if r.returncode != 0:
        return [], [], (r.stderr or r.stdout).strip().removeprefix("错误：")[:300] or "出图失败"
    res = json.loads(r.stdout)
    files, warn, errs = [], [], []
    for pg in res.get("pages", []):
        files += pg.get("files", [])
        warn += pg.get("warn", [])
        if pg.get("error"):
            errs.append(pg["error"])
    return files, warn, "；".join(errs) or None


def cmd_menu(a) -> int:
    folder, shop, menu = shop_and_menu(a.shop, a.menu_file, need_menu=True)
    today = today_of(a)
    print(f"价目表：{menu.path}（{len(menu.items)} 样，{len({i.cat for i in menu.items})} 个分类）")
    issues, asks = sc.validate(menu)
    print_items(issues)
    for q in asks:
        print(f"  ? 要本人确认：{q}")
    bad = sum(i[0] == "✗" for i in issues)
    if bad:
        print(f"结论：有 {bad} 处 ✗，请本人改好价目表再运行 menu，这次没有出图。")
        return 2
    if not issues:
        print("  ✓ 品名、规格或单位、价格都写清楚了")
    if a.no_image:
        print("结论：价目表没有 ✗。" + ("⚠ 建议改。" if issues else ""))
        return 0
    out = Path(a.out).expanduser() if a.out else (folder or menu.path.parent) / "菜单"
    out.mkdir(parents=True, exist_ok=True)
    for old in list(out.glob("菜单-手机*.png")) + [out / "菜单.pdf"]:
        old.unlink(missing_ok=True)
    a4 = out / "菜单.html"
    a4.write_text(menu_html(menu, shop, "a4", "菜单", today), encoding="utf-8")
    ph = out / "_菜单-手机.html"
    ph.write_text(menu_html(menu, shop, "phone", "菜单-手机", today), encoding="utf-8")
    pages = [{"html": str(a4.resolve()), "pdf": str((out / "菜单.pdf").resolve()), "width": 794, "height": 1123},
             {"html": str(ph.resolve()), "width": 540, "height": 960, "scale": 2}]
    files, warn, err = render(pages, out)
    ph.unlink(missing_ok=True)
    for w in warn:
        print(f"  ⚠ {w}")
    if err:
        print(f"✗ 出图没成功：{err}")
        print(f"  {a4} 已经生成，可以用浏览器打开后打印。")
        return 2
    print("生成了：")
    print(f"  {a4}（网页版，浏览器打开能直接打印）")
    for f in files:
        print(f"  {f}")
    print("成本那一列没有印上去。请本人逐张看一遍价格再打印、发出去。")
    return 0


# ---------------------------------------------------------------- check

def cmd_check(a) -> int:
    text = read_text(a.file)
    folder, shop, menu = None, None, None
    try:
        folder, shop, menu = shop_and_menu(a.shop)
    except UserError as ex:
        if a.shop:
            raise
        print(f"（没对店铺：{ex}）")
    plat = sc.norm_platform(a.platform)
    review = None
    if a.review:
        review = read_text(a.review) if Path(a.review).expanduser().is_file() else a.review
    rep = sc.check_copy(text, plat, shop, menu, today_of(a), review)
    print(f"核对：{a.file}（{plat}" + (f"；店铺 {folder.name}" if folder else "") + (f"；对照价目表 {len(menu.items)} 样" if menu else "") + "）")
    print_items(rep.items)
    for q in rep.asks:
        print(f"  ? 要本人确认：{q}")
    if rep.tips:
        print("顾客说的情况，处理时请留意：")
        print(f"  {rep.tips[0]}")
        for t in rep.tips[1:]:
            print(f"  - {t}")
    w = sum(i[0] == "⚠" for i in rep.items)
    if rep.danger:
        print("结论：顾客的话里有危险信号（见 ‼），先处理人的安全，回复的事放后面。")
    elif rep.bad:
        print(f"结论：有 {rep.bad} 处 ✗，改好再核对一次。")
    else:
        print("结论：可以发。" + (f"{w} 处 ⚠ 建议改。" if w else "") + "发之前请本人再看一遍。")
    return rep.code()


# ---------------------------------------------------------------- deal

def cmd_deal(a) -> int:
    rules = [sc.parse_rule(r) for r in a.rule or []]
    fee = dec(a.fee, "平台抽成")
    if fee is not None and fee >= 100:
        raise UserError("平台抽成是百分比，写 8 表示 8%")
    if not (rules or a.items or a.combo):
        raise UserError("要算什么：--rule 满50减10（看折下来几折）、--items \"牛肉面*2+卤蛋\"（算一单）、"
                        "--combo \"牛肉面+卤蛋+豆浆\" --price 25（算套餐）")
    bad = 0
    if rules and not a.items:
        print("优惠折下来几折：")
        for r in rules:
            for i, ln in enumerate(sc.describe_rule(r)):
                print(("  " if i == 0 else "    ") + ln)
        if len(rules) > 1:
            print("  几个优惠一起用时按写的顺序叠加；要算具体一单，加 --items")
    menu = None
    if a.items or a.combo:
        _, _, menu = shop_and_menu(a.shop, a.menu, need_menu=True)
    if a.items:
        lines = sc.parse_order(a.items, menu)
        total = sum((l.amount for l in lines), Decimal(0))
        print(f"这一单：{sc.order_text(lines)}")
        print(f"  合计 {sc.money(total)} 元")
        if rules:
            pay, steps = sc.apply_rules(rules, lines)
            for s in steps:
                print(f"  {s}")
            print(f"  实付 {sc.money(pay)} 元，{sc.zhe(pay, total)}，少收 {sc.money(total - pay)} 元")
        else:
            pay = total
        if any(r.kind == "充送" for r in rules):
            print("  · 充送按「充的钱 ÷ 能用的钱」折算，是用充值卡付这一单的实际收入")
        for ln in sc.margin_lines(pay, lines, fee):
            print(f"  {ln}")
            bad += "✗" in ln
        if rules and pay != total:
            for ln in sc.margin_lines(total, lines, fee):
                if ln.startswith("成本"):
                    print(f"  不打折时：{ln}")
    if a.combo:
        price = dec(a.price, "套餐价")
        if price is None:
            raise UserError("算套餐要写 --price 套餐价")
        lines = sc.parse_order(a.combo, menu)
        rows, probs = sc.combo_report(lines, price, dec(a.orig, "原价"), fee, a.name or "套餐")
        for i, ln in enumerate(rows):
            print(("" if i == 0 else "  ") + ln)
            bad += "✗" in ln
        for lv, msg in probs:
            print(f"  {lv} {msg}")
            bad += lv == "✗"
    if bad:
        print(f"结论：有 {bad} 处 ✗（亏本或原价对不上），怎么定价由老板决定。")
        return 2
    print("以上数字都是按价目表算的；平台抽成、成本以实际为准。")
    return 0


# ---------------------------------------------------------------- cal

def cmd_cal(a) -> int:
    today = today_of(a)
    start = parse_date(a.start, today) if a.start else today
    end = parse_date(a.end, today) if a.end else start + dt.timedelta(days=60)
    if a.end and end < start and not re.match(r"\d{4}", a.end):
        end = end.replace(year=end.year + 1)
    rows, notes = sc.calendar(start, end)
    print(f"{start.isoformat()} {sc.wk(start)} ～ {end.isoformat()} {sc.wk(end)}")
    for r in rows:
        print(f"  {r}")
    if not rows:
        print("  这段时间没有收录的节日和放假调休")
    for n in notes:
        print(f"  · {n}")
    return 0


# ---------------------------------------------------------------- poster

def cmd_poster(a) -> int:
    folder, shop, menu = shop_and_menu(a.shop)
    if folder is None:
        raise UserError("要先有店铺文件夹（new 店名）")
    if not shop.get("店名"):
        raise UserError(f"{folder / sc.SHOP_MD} 里没写店名")
    kind = a.kind or "活动海报"
    if kind not in ("活动海报", "朋友圈图"):
        raise UserError("店铺海报的类型写 活动海报 或 朋友圈图")
    if kind == "活动海报" and not a.time:
        raise UserError("活动海报要写 --time 活动时间，如「11月14日（周六）至16日（周一）」")
    po, pr = dec(a.orig, "原价"), dec(a.price, "价格")
    if po is not None and (pr is None or po <= pr):
        raise UserError("原价要比价格高；没有降价就不写原价")
    fields = [a.title, a.hl, a.tag, a.sub, *(a.point or []), a.time, a.cta]
    fields += [f"{a.price}元" if a.price else "", f"原价{a.orig}元" if a.orig else ""]
    rep = sc.check_copy("\n".join(x for x in fields if x), "海报", shop, menu, today_of(a))
    print_items(rep.items)
    for q in rep.asks:
        print(f"  ? 要本人确认：{q}")
    if rep.bad:
        print(f"结论：有 {rep.bad} 处 ✗，改好参数再生成，这次没有建文件夹。")
        return 2
    name = a.name or f"{today_of(a).strftime('%Y%m%d')}-{re.sub(r'[^0-9A-Za-z一-龥]+', '', a.title)[:12] or '海报'}"
    out = folder / "海报" / name
    if out.exists() and any(out.iterdir()) and not a.force:
        raise UserError(f"{out} 已经有了：换个 --name，或者加 --force 覆盖（会盖掉里面的 poster.md、资料.md）")
    out.mkdir(parents=True, exist_ok=True)
    qr = ""
    if a.qr:
        src = Path(a.qr).expanduser()
        if not src.is_file():
            raise UserError(f"找不到二维码图片：{a.qr}")
        if src.suffix.lower() not in (".png", ".jpg", ".jpeg", ".webp"):
            raise UserError("二维码要是 png、jpg 或 webp 图片")
        qr = "二维码" + src.suffix.lower()
        shutil.copyfile(src, out / qr)
    price = f"{sc.money(pr)}元" if pr is not None else ""
    orig = f"{sc.money(po)}元" if po is not None else ""
    spec = sc.poster_spec(shop, kind, a.title, a.hl or "", a.tag or "", a.sub or "", a.point or [], a.time or "",
                          price, orig, a.cta or "", qr, a.sizes or "")
    (out / "poster.md").write_text(spec, encoding="utf-8")
    extra = [f"活动时间：{a.time}" if a.time else "", f"活动价：{price}" if price else "", f"原价：{orig}" if orig else "",
             *(a.fact or [])]
    shop_md = (folder / sc.SHOP_MD).read_text(encoding="utf-8-sig")
    (out / "资料.md").write_text(sc.poster_facts(shop_md, menu, [x for x in extra if x]), encoding="utf-8")
    print(f"建好了：{out / 'poster.md'}、{out / '资料.md'}" + (f"、{out / qr}" if qr else ""))
    sp = sc.find_social_poster()
    if not sp:
        print("没装营销海报：请本人到技能库安装「营销海报」技能，装好后对这个文件夹运行它的 check 和 render。")
        return 0
    r = subprocess.run([sys.executable, str(sp), "check", str(out)], capture_output=True, text=True,
                       encoding="utf-8", errors="replace", timeout=120)
    print("营销海报的核对：")
    for ln in (r.stdout or r.stderr).strip().splitlines():
        print(f"  {ln}")
    if r.returncode != 0:
        print("结论：按上面营销海报的提示改 poster.md（或改参数加 --force 重新生成），再用营销海报出图。")
        return 2
    print(f"下一步：用营销海报的 render 出图（文件夹 {out}）；出图前它会请本人确认时间、价格、地点。")
    return 0


# ---------------------------------------------------------------- main

def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(prog="shop_tool.py", description="小商户工具", formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("new", help="建店铺文件夹")
    p.add_argument("name")
    p.add_argument("--dir", default=sc.SHOP_DIR)
    p.add_argument("--csv", action="store_true", help="价目表建成 价目表.csv（照老板给的照片或文字抄价目表时用）")
    p = sub.add_parser("menu", help="核对价目表、出菜单图")
    p.add_argument("menu_file", nargs="?")
    p.add_argument("--shop")
    p.add_argument("--out")
    p.add_argument("--no-image", action="store_true", help="只核对，不出图")
    p.add_argument("--today", help=argparse.SUPPRESS)
    p = sub.add_parser("check", help="核对要发出去的文字")
    p.add_argument("file")
    p.add_argument("--shop")
    p.add_argument("--platform", help="、".join(sc.PLATFORMS))
    p.add_argument("--review", help="顾客的评价原文（文件或直接写）")
    p.add_argument("--today", help=argparse.SUPPRESS)
    p = sub.add_parser("deal", help="优惠、套餐、毛利")
    p.add_argument("--shop")
    p.add_argument("--menu")
    p.add_argument("--rule", action="append", help="满50减10、每满100减20、8.8折、第2份半价、买3送1、立减5、充500送100；可写几次")
    p.add_argument("--items", help="这一单点了什么：牛肉面*2+卤蛋；同名不同规格写 珍珠奶茶（大杯）")
    p.add_argument("--combo", help="套餐里有什么，写法同 --items")
    p.add_argument("--price", help="套餐价")
    p.add_argument("--orig", help="套餐写的原价（不写就不核对）")
    p.add_argument("--name", help="套餐名")
    p.add_argument("--fee", help="平台抽成百分比，如 8")
    p = sub.add_parser("cal", help="节日、放假调休和周末")
    p.add_argument("--from", dest="start")
    p.add_argument("--to", dest="end")
    p.add_argument("--today", help=argparse.SUPPRESS)
    p = sub.add_parser("poster", help="生成营销海报的海报文件夹")
    p.add_argument("--shop")
    p.add_argument("--kind", help="活动海报（默认）或 朋友圈图")
    p.add_argument("--title", required=True)
    p.add_argument("--hl", help="标题里要加重的几个字")
    p.add_argument("--tag", help="角标，如 限时")
    p.add_argument("--sub", help="副标题")
    p.add_argument("--point", action="append", help="要点，可写几次")
    p.add_argument("--time", help="活动时间")
    p.add_argument("--price", help="活动价（元）")
    p.add_argument("--orig", help="原价（元），要比活动价高")
    p.add_argument("--cta", help="行动，如 到店出示海报")
    p.add_argument("--qr", help="二维码图片")
    p.add_argument("--sizes", help="竖版、方图、小红书、横版")
    p.add_argument("--fact", action="append", help="这次活动的其他数字和原话，写进 资料.md")
    p.add_argument("--name", help="海报文件夹名")
    p.add_argument("--force", action="store_true")
    p.add_argument("--today", help=argparse.SUPPRESS)
    sub.add_parser("doctor")
    a = ap.parse_args(argv)
    try:
        return {"new": cmd_new, "menu": cmd_menu, "check": cmd_check, "deal": cmd_deal, "cal": cmd_cal,
                "poster": cmd_poster, "doctor": cmd_doctor}[a.cmd](a)
    except UserError as e:
        print(f"✗ {e}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
