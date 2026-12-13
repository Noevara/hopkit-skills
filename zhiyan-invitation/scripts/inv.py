"""请柬·邀请函：婚礼、订婚、生日、寿宴、满月、百日、升学、乔迁、开业、会议、活动，填好日期、地点、主人，
出手机分享用的长图或打印用的 A5 / A4 图片；给一份宾客名单就每人一张、写好名字，另合成一个 PDF 方便打印；
自动写上星期和农历，查某个月哪天是周末、黄历宜嫁娶；核对已有文字里的日期和星期、农历对不对得上。不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import datetime as dt
import io
import re
import sys
from pathlib import Path

import hk_route as hk
import inv_draw as D

WEEK = "一二三四五六日"
KINDS = {
    "婚礼": {"big": "囍", "title": "婚礼请柬", "event": "举行结婚典礼", "serve": "敬备喜宴 恭候光临", "two": True},
    "订婚": {"big": "囍", "title": "订婚宴请柬", "event": "举行订婚仪式", "serve": "敬备薄宴 恭候光临", "two": True},
    "生日": {"title": "生日宴请柬", "event": "为{host}庆祝{age}生日", "serve": "敬备薄宴 恭候光临"},
    "寿宴": {"big": "寿", "title": "寿宴请柬", "event": "为{host}庆贺{age}", "serve": "敬备寿宴 恭候光临"},
    "满月": {"title": "满月宴请柬", "event": "为{host}举办满月宴", "serve": "敬备薄宴 恭候光临"},
    "百日": {"title": "百日宴请柬", "event": "为{host}举办百日宴", "serve": "敬备薄宴 恭候光临"},
    "升学": {"title": "升学宴请柬", "event": "为{host}举办升学宴", "serve": "敬备薄宴 恭候光临"},
    "乔迁": {"title": "乔迁宴请柬", "event": "喜迁新居 举办乔迁宴", "serve": "敬备薄宴 恭候光临"},
    "开业": {"title": "邀请函", "event": "举行{event}开业庆典", "formal": True},
    "会议": {"title": "邀请函", "event": "举办{event}", "formal": True},
    "活动": {"title": "邀请函", "event": "举办{event}", "formal": True},
}
DEFAULT_STYLE = {"婚礼": "红金", "订婚": "红金", "寿宴": "红金", "生日": "粉色", "满月": "粉色", "百日": "粉色",
                 "升学": "中国红", "乔迁": "白金", "开业": "中国红", "会议": "商务蓝", "活动": "商务蓝"}


def cn_num(n):
    d = "零一二三四五六七八九"
    if n < 10:
        return d[n]
    if n < 20:
        return "十" + (d[n % 10] if n % 10 else "")
    if n < 100:
        return d[n // 10] + "十" + (d[n % 10] if n % 10 else "")
    r = n % 100
    return d[n // 100] + "百" + ("" if not r else ("零" + d[r] if r < 10 else cn_num(r) if r >= 20 else "一" + cn_num(r)))


def parse_date(s):
    m = re.fullmatch(r"\s*(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?\s*", s or "")
    if not m:
        raise hk.UserError(f"日期写成 2027-05-01：{s}")
    try:
        return dt.date(int(m[1]), int(m[2]), int(m[3]))
    except ValueError:
        raise hk.UserError(f"没有这一天：{s}") from None


def parse_time(s):
    if not s:
        return None
    m = re.fullmatch(r"\s*(\d{1,2})\s*[:：点]\s*(\d{1,2})?\s*分?\s*", s)
    if not m or int(m[1]) > 23 or int(m[2] or 0) > 59:
        raise hk.UserError(f"时间写成 11:58 或 18:30：{s}")
    return int(m[1]), int(m[2] or 0)


def lunar(d):
    from lunar_python import Solar
    lu = Solar.fromYmd(d.year, d.month, d.day).getLunar()
    return lu


def lunar_text(d, year=True):
    lu = lunar(d)
    return ("农历" + (lu.getYearInGanZhi() + "年" if year else "") + lu.getMonthInChinese() + "月" + lu.getDayInChinese())


def date_text(d):
    return f"{d.year} 年 {d.month} 月 {d.day} 日（星期{WEEK[d.weekday()]}）"


def time_text(t):
    if not t:
        return ""
    h, m = t
    part = "上午" if h < 11 else "中午" if h < 13 else "下午" if h < 18 else "晚上"
    return f"{part} {h}:{m:02d}"


def hosts(a, k):
    h = (a.host or "").strip()
    if not h:
        need = "新郎、新娘名字（--host '张三 李四'）" if k.get("two") else "主人或主办单位（--host）"
        raise hk.UserError(f"缺{need}")
    if k.get("two"):
        ps = [p for p in re.split(r"[\s、,，&＆和与]+", h) if p]
        if len(ps) != 2:
            raise hk.UserError(f"--host 写两个名字，空格分开：'张三 李四'（新郎在前）：{h}")
        return ps
    return [h]


def age_text(kind, age):
    if not age:
        return ""
    if kind == "寿宴":
        return f"{cn_num(age)}大寿" if age % 10 == 0 else f"{cn_num(age)}岁寿辰"
    return f"{age}岁"


def build_blocks(a, kind, guest=None):
    k = KINDS[kind]
    d = parse_date(a.date)
    t = parse_time(a.time)
    hs = hosts(a, k)
    host = hs[0]
    title = a.title or k["title"]
    event = k["event"].format(host=host, age=age_text(kind, a.age), event=a.event or "")
    if kind == "寿宴" and not a.age:
        event = f"为{host}举办寿宴"
    if "{event}" in k["event"] and not a.event:
        raise hk.UserError(f"{kind}要写名称：--event '2027 年度合作伙伴大会'")
    place = " ".join(x for x in (a.place, a.address) if x)
    if a.body:
        a.body = a.body.replace("\\n", "\n")
    B = D.Block
    bl = []
    if k.get("formal"):
        bl += [B("text", title, "title", 92, "title", spacing=30, after=10), B("rule")]
        if a.event:
            bl.append(B("text", a.event, "title", 40, "text", after=40))
        else:
            bl.append(B("gap", size=30))
        if guest is not None:
            bl.append(B("guest", ("尊敬的 ", guest, "："), "serif", 34, "text", align="left", after=10))
        else:
            bl.append(B("text", "尊敬的嘉宾：", "serif", 34, "text", align="left", after=10))
        body = a.body or (f"{host}定于 {d.year} 年 {d.month} 月 {d.day} 日{time_text(t).split(' ')[0] if t else ''}"
                          f"{'在' + a.place if a.place else ''}{event}，诚挚邀请您拨冗出席。")
        bl.append(B("text", body, "serif", 32, "text", align="left", indent=True, line=1.8, after=24))
        info = [f"时间：{date_text(d)} {time_text(t)}".rstrip()]
        if place:
            info.append(f"地点：{place}")
        info += [x for x in (a.extra or [])]
        if a.contact:
            info.append(f"联系人：{a.contact}")
        bl.append(B("text", "\n".join(info), "serif", 30, "text", align="left", line=1.75, after=50))
        today = dt.date.today() if not a.sign_date else parse_date(a.sign_date)
        bl.append(B("text", f"{host}\n{today.year} 年 {today.month} 月 {today.day} 日", "serif", 30, "text",
                    align="right", line=1.7))
        return bl
    if k.get("big"):
        bl.append(B("text", k["big"], "title", 220, "title", line=1.25, after=0))
    bl += [B("text", title, "title", 64, "title", spacing=16, after=6), B("rule")]
    if k.get("two"):
        bl.append(B("text", f"新郎 {hs[0]}　　新娘 {hs[1]}", "serif", 40, "text", after=30))
    else:
        bl.append(B("gap", size=24))
    if guest is not None:
        bl.append(B("guest", ("诚邀 ", guest, ""), "serif", 36, "text", after=36))
    if a.body:
        main = a.body
    else:
        main = f"谨定于 {date_text(d)}\n{lunar_text(d)}　{time_text(t)}".rstrip() + f"\n{event}\n{k['serve']}"
    bl.append(B("text", main, "serif", 36, "text", line=1.8, after=36))
    if place:
        bl.append(B("text", "地点：" + a.place + (f"\n{a.address}" if a.address else ""), "serif", 32, "text",
                    line=1.7, after=20))
    extra = list(a.extra or [])
    if a.contact:
        extra.append(f"联系人：{a.contact}")
    if extra:
        bl.append(B("text", "\n".join(extra), "serif", 28, "sub", line=1.7, after=20))
    sign = ("　".join(hs) if k.get("two") else host) + "　敬邀"
    bl.append(B("text", sign, "serif", 34, "text", align="right" if not k.get("two") else "center"))
    return bl


def read_guests(src):
    p = Path(src).expanduser()
    if not p.exists() and not re.search(r"\.(txt|csv|xlsx|xlsm)$", src, re.I):
        names = [x.strip() for x in re.split(r"[,，、;；\n]", src) if x.strip()]
    else:
        f = hk.need_file(src, ".txt", ".csv", ".xlsx", ".xlsm")
        rows = []
        if f.suffix.lower() in (".xlsx", ".xlsm"):
            from openpyxl import load_workbook
            ws = load_workbook(f, read_only=True, data_only=True).worksheets[0]
            rows = [[("" if v is None else str(v).strip()) for v in r] for r in ws.iter_rows(values_only=True)]
        else:
            import csv
            t = hk.read_text(f)
            rows = [r for r in csv.reader(io.StringIO(t))] if f.suffix.lower() == ".csv" else [[x] for x in t.splitlines()]
        rows = [r for r in rows if r and r[0].strip()]
        if rows and re.fullmatch(r"(姓名|名字|宾客|嘉宾|客人|名单|name)", rows[0][0].strip(), re.I):
            rows = rows[1:]
        names = []
        for r in rows:
            nm = r[0].strip()
            if len(r) > 1 and r[1].strip() and not nm.endswith(r[1].strip()):
                nm += r[1].strip() if len(r[1].strip()) <= 4 else ""
            names.append(re.sub(r"\s+", " ", nm))
    seen, out, dup = set(), [], []
    for n in names:
        if n in seen:
            dup.append(n)
            continue
        seen.add(n)
        out.append(n)
    if not out:
        raise hk.UserError("名单是空的：一行一个名字（可以带称呼，比如「张三 先生」「王总」）")
    long_ = [n for n in out if len(n) > 12]
    return out, dup, long_


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "_", s).strip("_")[:30] or "宾客"


def cmd_make(a):
    if a.kind not in KINDS:
        raise hk.UserError(f"没有「{a.kind}」，有：{'、'.join(KINDS)}")
    style = a.style or DEFAULT_STYLE[a.kind]
    if style not in D.STYLES:
        raise hk.UserError(f"没有「{style}」这个样式，有：{'、'.join(D.STYLES)}")
    d = parse_date(a.date)
    warn = []
    if d < dt.date.today():
        warn.append(f"日期 {d} 已经过去了，确认一下年份")
    if a.time and parse_time(a.time)[0] < 7:
        warn.append(f"时间 {a.time} 是清早，确认一下是不是写成了 12 小时制（下午 6 点写 18:00）")
    build_blocks(a, a.kind, "张三" if a.guests else None)
    stem = a.title or KINDS[a.kind]["title"]
    if not a.guests:
        img = D.render(build_blocks(a, a.kind, "" if a.blank else None), a.size, style, a.font)
        out = hk.new_path(Path(a.out).expanduser() if a.out else Path(f"{stem}-{d}.png"))
        if out.suffix.lower() == ".pdf":
            buf = io.BytesIO()
            img.save(buf, "JPEG", quality=92, dpi=(D.SIZES[a.size][2],) * 2)
            D.pdf([buf.getvalue()], out, a.size)
        else:
            img.save(out.with_suffix(".png"), dpi=(D.SIZES[a.size][2],) * 2)
            out = out.with_suffix(".png")
        print(f"做好了：{out}")
    else:
        names, dup, long_ = read_guests(a.guests)
        folder = hk.new_path(Path(a.out).expanduser() if a.out else Path(f"{stem}-{d}"))
        folder.mkdir(parents=True)
        jpgs = []
        for i, nm in enumerate(names, 1):
            img = D.render(build_blocks(a, a.kind, nm), a.size, style, a.font)
            img.save(folder / f"{i:03d}-{safe(nm)}.png", dpi=(D.SIZES[a.size][2],) * 2)
            buf = io.BytesIO()
            img.save(buf, "JPEG", quality=90, dpi=(D.SIZES[a.size][2],) * 2)
            jpgs.append(buf.getvalue())
        n = D.pdf(jpgs, folder / "全部-打印用.pdf", a.size)
        print(f"做好了：{folder}/ 里 {len(names)} 张图（001-名字.png），另有「全部-打印用.pdf」{n} 页")
        if dup:
            warn.append("名单里重复的只做了一张：" + "、".join(dup))
        if long_:
            warn.append("这些名字很长，看看是不是两个人写在了一行：" + "、".join(long_[:5]))
    W, H, dpi = D.SIZES[a.size]
    print(f"{a.kind}，样式 {style}，尺寸 {a.size}（{W}×{H} 像素" +
          (f"，打印 {W / dpi * 2.54:.1f}×{H / dpi * 2.54:.1f} 厘米）" if a.size != "手机" else "，适合微信发送）"))
    print(f"日期：{date_text(d)}，{lunar_text(d)}")
    for w in warn:
        print("注意：" + w)
    return 0


def cmd_days(a):
    m = re.fullmatch(r"\s*(\d{4})\s*[-/.年]\s*(\d{1,2})\s*月?\s*", a.month)
    if not m or not 1 <= int(m[2]) <= 12:
        raise hk.UserError(f"月份写成 2027-05：{a.month}")
    y, mo = int(m[1]), int(m[2])
    d = dt.date(y, mo, 1)
    print(f"{y} 年 {mo} 月" + ("（只列周末）" if a.weekend else "") + (f"（只列宜「{a.yi}」）" if a.yi else "") + "：")
    hit = 0
    while d.month == mo:
        lu = lunar(d)
        yi = lu.getDayYi()
        if (not a.weekend or d.weekday() >= 5) and (not a.yi or a.yi in yi):
            hol = holiday(d)
            print(f"  {d.month} 月 {d.day:>2} 日 星期{WEEK[d.weekday()]}  {lunar_text(d, False)}"
                  + (f"  [{hol}]" if hol else "") + (f"  宜：{'、'.join(yi[:6])}" if a.yi or a.show_yi else ""))
            hit += 1
        d += dt.timedelta(days=1)
    if not hit:
        print("  （没有符合的日子）")
    if a.yi or a.show_yi:
        print("\n黄历宜忌是民俗说法，仅供参考；定日子主要看场地、亲友能不能到。")
    return 0


def holiday(d):
    try:
        from lunar_python.util import HolidayUtil
        h = HolidayUtil.getHoliday(d.year, d.month, d.day)
        if h:
            return h.getName() + ("调休上班" if h.isWork() else "放假")
    except Exception:  # noqa: BLE001
        pass
    lu = lunar(d)
    fs = list(lu.getFestivals()) + list(d and lunar_solar_fest(d))
    return "、".join(fs)


def lunar_solar_fest(d):
    from lunar_python import Solar
    return Solar.fromYmd(d.year, d.month, d.day).getFestivals()


DATE_RX = re.compile(r"(?:(\d{4})\s*年\s*)?(\d{1,2})\s*月\s*(\d{1,2})\s*[日号]")
WEEK_RX = re.compile(r"(?:星期|周|礼拜)([一二三四五六日天])")
LUNAR_RX = re.compile(r"农历\s*(?:[甲乙丙丁戊己庚辛壬癸][子丑寅卯辰巳午未申酉戌亥]年)?\s*(闰?[正一二三四五六七八九十冬腊]+)\s*月\s*"
                      r"(初[一二三四五六七八九十]|十[一二三四五六七八九]?|二十|廿[一二三四五六七八九]|三十)")


def cmd_check(a):
    p = Path(a.text).expanduser()
    if p.exists() and p.is_file():
        f = hk.need_file(a.text, ".txt", ".md", ".docx")
        if f.suffix.lower() == ".docx":
            from docx import Document
            t = "\n".join(x.text for x in Document(str(f)).paragraphs)
        else:
            t = hk.read_text(f)
    else:
        t = a.text
    year = int(a.year) if a.year else None
    bad, n = [], 0
    for m in DATE_RX.finditer(t):
        y = int(m[1]) if m[1] else year
        if m[1]:
            year = y
        if not y:
            bad.append(f"「{m[0]}」没写年份，加 --year 2027 再核对")
            continue
        try:
            d = dt.date(y, int(m[2]), int(m[3]))
        except ValueError:
            bad.append(f"「{m[0]}」没有这一天")
            continue
        n += 1
        tail = t[m.end():m.end() + 40]
        w = WEEK_RX.search(tail[:14])
        if w:
            want = WEEK[d.weekday()]
            got = "日" if w[1] == "天" else w[1]
            if got != want:
                bad.append(f"「{m[0]}」是星期{want}，文里写的是「{w[0]}」")
        lm = LUNAR_RX.search(tail)
        if lm:
            lu = lunar(d)
            want = lu.getMonthInChinese() + "月" + lu.getDayInChinese()
            got = lm[1] + "月" + lm[2]
            if got.replace("冬", "十一").replace("腊", "十二") != want.replace("冬", "十一").replace("腊", "十二"):
                bad.append(f"「{m[0]}」是农历{want}，文里写的是「{lm[0]}」")
            gz = re.search(r"([甲乙丙丁戊己庚辛壬癸][子丑寅卯辰巳午未申酉戌亥])年", lm[0])
            if gz and gz[1] != lu.getYearInGanZhi():
                bad.append(f"「{m[0]}」农历是{lu.getYearInGanZhi()}年，文里写的是「{gz[0]}」")
    for m in re.finditer(r"(\d{1,2})\s*[:：]\s*(\d{2})", t):
        if int(m[1]) > 23 or int(m[2]) > 59:
            bad.append(f"时间「{m[0]}」不对")
    if not n and not bad:
        print("没找到「2027 年 5 月 1 日」这样的日期。")
        return 0
    print(f"核对了 {n} 个日期。")
    if bad:
        print("对不上的：")
        for b in bad:
            print("  - " + b)
        return 1
    print("日期、星期、农历都对得上。")
    return 0


def cmd_styles(a):
    print("类型（--kind）：" + "、".join(KINDS))
    print("样式（--style）：")
    for k, v in D.STYLES.items():
        used = "、".join(x for x, s in DEFAULT_STYLE.items() if s == k)
        print(f"  {k}：底色 {v['bg']}，强调 {v['accent']}" + (f"（{used}默认）" if used else ""))
    print("尺寸（--size）：" + "；".join(f"{k} {w}×{h}" for k, (w, h, _) in D.SIZES.items()))
    return 0


def doctor():
    import PIL
    import lunar_python  # noqa: F401
    print(f"Python {sys.version.split()[0]}，Pillow {PIL.__version__}，lunar_python 可用")
    for kind in ("title", "serif", "sans"):
        try:
            print(f"{kind} 字体：{D.font_path(kind)[0]}")
        except hk.UserError as e:
            print(f"{kind} 字体：{e}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="inv.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("make", help="做请柬 / 邀请函")
    c.add_argument("--kind", required=True, help="、".join(KINDS))
    c.add_argument("--host", help="主人 / 主办单位；婚礼、订婚写两个名字 '张三 李四'")
    c.add_argument("--date", required=True, help="2027-05-01")
    c.add_argument("--time", help="11:58")
    c.add_argument("--place", help="酒店 / 会场名")
    c.add_argument("--address", help="详细地址")
    c.add_argument("--event", help="会议、活动、开业的名称")
    c.add_argument("--age", type=int, help="生日、寿宴的岁数")
    c.add_argument("--title", help="改大标题")
    c.add_argument("--body", help="自己写正文，换行用 \\n")
    c.add_argument("--extra", nargs="+", help="补充几行：'着装：正装' '请于 4 月 20 日前回复'")
    c.add_argument("--contact", help="联系人和电话")
    c.add_argument("--sign-date", help="落款日期，默认今天（会议、活动、开业）")
    c.add_argument("--guests", help="宾客名单 .txt / .csv / .xlsx，或 '张三先生,李四女士'")
    c.add_argument("--blank", action="store_true", help="留一条空线手写名字")
    c.add_argument("--style", help="、".join(D.STYLES))
    c.add_argument("--size", default="手机", choices=tuple(D.SIZES))
    c.add_argument("--font", help="字体文件路径")
    c.add_argument("--out")
    c = s.add_parser("days", help="列出某个月的日子：星期、农历、节假日、宜忌")
    c.add_argument("month", help="2027-05")
    c.add_argument("--weekend", action="store_true")
    c.add_argument("--yi", help="只列宜做某事的日子，比如 嫁娶")
    c.add_argument("--show-yi", action="store_true")
    c = s.add_parser("check", help="核对文字里的日期和星期、农历对不对得上")
    c.add_argument("text", help="文件（.txt/.md/.docx）或一段文字")
    c.add_argument("--year", help="文里没写年份时用哪年")
    s.add_parser("styles", help="类型、样式、尺寸")
    return hk.run(p, {"make": cmd_make, "days": cmd_days, "check": cmd_check, "styles": cmd_styles}, argv)


if __name__ == "__main__":
    sys.exit(main())
