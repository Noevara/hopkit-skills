"""营销海报的核对：广告法用语、承诺、价格、日期和星期、数字出处、二维码、本人要确认的事。"""
from __future__ import annotations

import datetime as dt
import re
from pathlib import Path

import zy_check as ck
import zy_media as zm

KINDS = {
    "活动海报": ("活动", "讲座", "直播", "沙龙", "分享会", "活动海报"),
    "课程海报": ("课程", "训练营", "课", "社群", "课程海报"),
    "朋友圈图": ("朋友圈", "朋友圈图", "宣传图"),
    "视频封面": ("封面", "视频封面", "视频号封面", "抖音封面", "b站封面"),
}
# 尺寸：模板代号、页面宽高（2 倍出图）、文件名、说明
SIZES = {
    "竖版": ("v", 540, 960, "9x16", "9:16，朋友圈、视频号 / 抖音竖屏封面、手机全屏看"),
    "小红书": ("p", 540, 720, "3x4", "3:4，小红书"),
    "方图": ("s", 540, 540, "1x1", "1:1，朋友圈九宫格、微信群"),
    "横版": ("h", 960, 540, "16x9", "16:9，B 站、视频号横屏封面、公众号文中"),
}
SIZE_ALIAS = {"9:16": "竖版", "9x16": "竖版", "竖": "竖版", "竖图": "竖版", "抖音": "竖版", "视频号": "竖版",
              "3:4": "小红书", "3x4": "小红书", "xhs": "小红书",
              "1:1": "方图", "1x1": "方图", "方": "方图", "正方形": "方图",
              "16:9": "横版", "16x9": "横版", "横": "横版", "横图": "横版", "b站": "横版"}
DEFAULT_SIZES = {"活动海报": ["竖版", "方图", "小红书"], "课程海报": ["竖版", "方图", "小红书"],
                 "朋友圈图": ["方图", "竖版"], "视频封面": ["竖版", "小红书", "横版"]}
FIELDS = {"类型": "kind", "尺寸": "sizes", "标题": "title", "重点": "hl", "角标": "tag", "副标题": "sub",
          "时间": "time", "地点": "place", "主讲": "speaker", "价格": "price", "原价": "orig", "名额": "seats",
          "行动": "cta", "二维码": "qr", "照片": "photo", "背景": "bg", "底部": "note"}
# 这几项是本人给的事实（报名信息），不按资料核对数字，改成交给本人确认
FACT_FIELDS = ("time", "place", "price", "orig", "seats", "note")

# 广告法第九条和市场监管的常见判例；zm.ABSOLUTE 之外再补营销里常见的
AD_WORDS = re.compile(
    r"首个|首家|首创|独家|王牌|领先|领导品牌|NO\.?\s?1\b|TOP\s?1\b|第一品牌|世界级|国际级|顶尖|顶级|极品|极致|"
    r"绝无仅有|史无前例|前无古人|万能|永久|全网最低|最低价|最便宜|销量冠军|冠军|独一无二|无与伦比|最后一波|"
    r"国家(级|认证|推荐|指定)|(央视|官方|政府|教育部|国务院)(推荐|指定|认证|合作)", re.I)
PROMISE_EXTRA = re.compile(
    r"包过|保过|包会|包教包会|稳过|保录(用|取)?|包录(用|取)?|包中|包发|包上岸|必过|必上岸|(提分|提高|提升)\s*\d+\s*(分|%|倍)|"
    r"(学|用)完(就|即|立刻|马上)[^，。！？\n]{0,6}(涨|发|过|赚|上岸)|零风险|无效退款|不(过|会)全额退")
URGENT = re.compile(r"限时|仅剩|只剩|最后\s*\d*\s*(天|个|名|席)|倒计时|今晚截止|随时涨价|即将涨价|限量|抢")
INSTITUTION = re.compile(r"公务员|事业单位|事业编|体制内|在编|国企|央企|公立(医院|学校)|选调|军人|部队|警察|公安|法官|检察|"
                         r"高校老师|大学老师|中学老师|小学老师|教师|医生|护士|辅导员")
WEEK = "一二三四五六日天"
DATE_RX = re.compile(r"(?:(\d{4})\s*[年./-]\s*)?(\d{1,2})\s*[月./-]\s*(\d{1,2})\s*[日号]?"
                     r"(?:\s*[（(]?\s*(?:周|星期|礼拜)([一二三四五六日天])\s*[）)]?)?")
NUM_RX = re.compile(r"\d+(?:\.\d+)?")
# 0～10 的小数字通用核对不管；海报上「10 年经验」「5 万学员」「3 倍」这类是卖点，单独核对
SMALL_CLAIM = re.compile(r"(?<![\d.])(\d{1,2})\s*(?:多|余|\+)?\s*(年|万|倍)")
CLAIM = re.compile(r"(?<![\d.])(\d[\d,.]*)\s*(?:\+|多|余|万)*\s*(?:名|位)?\s*"
                   r"(?:人|学员|学生|博士生|硕士生|博士|硕士|研究生|家长|用户|粉丝|年|%|倍|期)")


def norm_kind(s: str) -> str:
    s = (s or "").strip().lower()
    for k, al in KINDS.items():
        if s == k or s in al:
            return k
    raise zm.UserError(f"类型「{s}」不认识，可以写：{'、'.join(KINDS)}")


def norm_sizes(s: str, kind: str) -> list[str]:
    parts = [p for p in re.split(r"[、,，\s/]+", s or "") if p]
    if not parts:
        return DEFAULT_SIZES[kind]
    out = []
    for p in parts:
        k = p if p in SIZES else SIZE_ALIAS.get(p.lower())
        if not k:
            raise zm.UserError(f"尺寸「{p}」不认识，可以写：{'、'.join(SIZES)}（或 9:16、3:4、1:1、16:9）")
        if k not in out:
            out.append(k)
    return out


def parse(md: str) -> dict:
    p = {v: "" for v in FIELDS.values()}
    p.update(points=[], junk=[])
    for ln in zm.strip_comments(md).splitlines():
        if not ln.strip() or ln.lstrip().startswith("#"):
            continue
        m = re.match(r"^\s*[-*+]\s*([^：:]+)[：:]\s*(.*)$", ln)
        k = m.group(1).strip() if m else ""
        if k == "要点":
            if m.group(2).strip():
                p["points"].append(m.group(2).strip())
        elif k in FIELDS:
            p[FIELDS[k]] = m.group(2).strip()
        else:
            p["junk"].append(ln.strip())
    return p


def first_num(s: str) -> float | None:
    m = NUM_RX.search((s or "").replace(",", ""))
    return float(m.group(0)) if m else None


def date_items(text: str, today: dt.date) -> list[tuple[str, str, str]]:
    out = []
    for m in DATE_RX.finditer(zm.nfkc(text)):
        y, mo, d, wk = m.group(1), int(m.group(2)), int(m.group(3)), m.group(4)
        if not (1 <= mo <= 12 and 1 <= d <= 31):
            continue
        yr = int(y) if y else today.year
        try:
            day = dt.date(yr, mo, d)
            if not y and (today - day).days > 60:
                day = dt.date(yr + 1, mo, d)
        except ValueError:
            out.append(("✗", "时间", f"「{m.group(0)}」没有这一天"))
            continue
        if wk:
            real = WEEK[day.weekday()]
            if WEEK.index(wk) % 7 != day.weekday() and not (wk == "天" and real == "日"):
                out.append(("✗", "时间", f"「{m.group(0).strip()}」：{day:%Y-%m-%d} 是周{real}，不是周{wk}"))
        if day < today:
            out.append(("⚠", "时间", f"「{m.group(0).strip()}」已经过去了（今天 {today:%m-%d}）；跨年的活动请写上年份"))
    return out


def number_units(folder: Path, pd: Path | None) -> list[tuple[str, str]]:
    units = []
    for f in sorted([*folder.glob("资料*.md"), *folder.glob("资料*.txt"),
                     *(folder / "资料").glob("*.md"), *(folder / "资料").glob("*.txt")]):
        units.append((f"资料 {f.name}", f.read_text(encoding="utf-8", errors="replace")))
    if pd:
        for name in ("profile.md", "voice.md"):
            if (pd / name).exists():
                units.append((f"档案 {name}", (pd / name).read_text(encoding="utf-8")))
        for f in sorted((pd / "旧文").glob("[0-9][0-9]-*.md")) if (pd / "旧文").is_dir() else []:
            units.append((f"旧文 {f.name[:2]}", f.read_text(encoding="utf-8")))
    return units


def identity(pd: Path | None) -> str:
    if not pd or not (pd / "profile.md").exists():
        return ""
    me = zm.find_section(zm.sections(zm.strip_comments((pd / "profile.md").read_text(encoding="utf-8"))), "我是谁") or ""
    m = re.search(r"身份[：:]\s*(.+)", me)
    own = [c for c in re.split(r"[，,。；;]", m.group(1) if m else "") if not re.search(r"给|(?<!作)为|帮|服务|面向|客户", c)]
    hit = INSTITUTION.search("。".join(own))
    return hit.group(0) if hit else ""


def check(folder: Path, p: dict, spec_md: str, ws: Path | None, today: dt.date | None = None):
    """返回 (问题 [(级别, 位置, 说明)], 本人确认 [说明], 类型, 尺寸)。级别：✗ / 待 / ⚠ / ·。"""
    today = today or dt.date.today()
    items, ask = [], []
    add = lambda *it: items.append(it)  # noqa: E731
    ph = zm.placeholders(zm.strip_comments(spec_md))
    if ph:
        add("待", "待填写", f"{len(ph)} 处：" + "；".join(dict.fromkeys(ph)))
    try:
        kind = norm_kind(p["kind"] or "活动海报")
    except zm.UserError as e:
        add("✗", "类型", str(e))
        kind = "活动海报"
    try:
        sizes = norm_sizes(p["sizes"], kind)
    except zm.UserError as e:
        add("✗", "尺寸", str(e))
        sizes = DEFAULT_SIZES[kind]
    if p["junk"]:
        add("✗", "格式", f"有 {len(p['junk'])} 行没认出来（「{p['junk'][0][:20]}」…）：每项一行，写成「- 标题：……」；"
            f"能写的项：{'、'.join([*FIELDS, '要点'])}")
    title = re.sub(r"\s*[|｜]\s*", "", p["title"])
    if not title:
        add("✗", "标题", "没写标题")
    elif zm.char_count(title) > 24:
        add("⚠", "标题", f"{zm.char_count(title)} 字，海报上一眼看不完，16 字以内最好")
    if p["hl"] and not any(p["hl"] in seg for seg in re.split(r"\s*[|｜]\s*", p["title"])):
        add("✗", "重点", f"「{p['hl']}」在标题的同一行里找不到，要和标题里的字一模一样、不能跨「|」")
    if len(p["points"]) > 4:
        add("⚠", "要点", f"{len(p['points'])} 条，海报只放前 4 条（小红书、横版放前 3 条；方图有报名信息时不放要点）")
    for k in ("qr", "photo", "bg"):
        if p[k] and not (folder / p[k]).is_file():
            add("✗", {"qr": "二维码", "photo": "照片", "bg": "背景"}[k], f"{folder.name}/{p[k]} 不存在")

    cover = kind == "视频封面"
    if cover:
        for k, name in (("qr", "二维码"), ("price", "价格"), ("cta", "行动")):
            if p[k]:
                add("·", name, "视频封面不放这一项（平台不让在封面导流），出图时略过")
    else:
        if kind == "活动海报" and not p["time"]:
            add("✗", "时间", "活动海报要写时间（几月几日、周几、几点）")
        if kind == "课程海报" and not (p["time"] or p["price"]):
            add("⚠", "信息", "课程海报没写时间也没写价格，看的人不知道怎么报名")
        if re.search(r"扫码|二维码|长按|识别", p["cta"]) and not p["qr"]:
            add("✗", "二维码", f"行动写了「{p['cta']}」，但没给二维码图片（「- 二维码：文件名」）")
        if p["qr"] and "小红书" in sizes:
            add("·", "二维码", "小红书版不放二维码（平台算导流，会限流）；其他尺寸照放")
        now, was = first_num(p["price"]), first_num(p["orig"])
        if p["price"] and now is None and not re.search(r"免费|0\s*元", p["price"]):
            add("⚠", "价格", f"「{p['price']}」里没有数字，写成「¥199」或「免费」")
        if p["orig"]:
            if not p["price"]:
                add("✗", "原价", "写了原价没写价格")
            elif was is not None and now is not None and was <= now:
                add("✗", "原价", f"原价 {p['orig']} 不比现价 {p['price']} 高")
            else:
                ask.append(f"原价「{p['orig']}」：要真的按这个价卖过（一般指前 7 天内有过成交）。"
                           "没卖过的「原价」「划线价」属于虚构原价，市场监管会罚；拿不准就删掉原价")
        if p["price"]:
            ask.append(f"价格「{p['price']}」和报名页、收款页上的一致；有优惠的写清楚截止时间")
        if p["seats"]:
            ask.append(f"名额「{p['seats']}」是真的；名额满了要及时撤图，不能一直挂着「仅剩」")
        if p["note"]:
            ask.append(f"底部说明「{p['note'][:40]}」：退款、赠品、证书这类承诺要能兑现")
        if p["time"]:
            ask.append(f"时间「{p['time']}」和报名页、群公告一致")
        inst = identity(zm.profile_dir(ws) if ws else None)
        if inst and (p["price"] or kind == "课程海报"):
            ask.append(f"档案里身份是「{inst}」：收费的课程和活动属于有偿兼职，很多单位要报批或不允许，先查清本单位规定")

    shown = {k: p[k] for k in FIELDS.values() if not (cover and k in ("qr", "price", "orig", "seats", "cta", "time", "place"))}
    allt = "\n".join([*(str(v) for k, v in shown.items() if k not in ("kind", "sizes", "qr", "photo", "bg")), *p["points"]])
    for lv, wh, msg in date_items("\n".join([p["time"], p["sub"], *p["points"], p["note"]]), today):
        add(lv, wh, msg)

    strict = kind in ("活动海报", "课程海报") or bool(p["price"])
    pd = zm.profile_dir(ws) if ws else None
    style_md = (pd / "style.md").read_text(encoding="utf-8") if pd and (pd / "style.md").exists() else ""
    for lv, wh, msg in ck.wording_items(allt, style_md):
        if wh == "AI 腔":
            continue
        if wh == "绝对化用语":
            lv, msg = ("✗" if strict else "⚠"), msg + "（广告法第九条）"
        add(lv, wh, msg)
    seen = set()
    for m in AD_WORDS.finditer(allt):
        if m.group(0) not in seen and not any(m.group(0) in i[2] for i in items):
            seen.add(m.group(0))
            add("✗" if strict else "⚠", "广告法", f"「{m.group(0)}」：广告里不能用，删掉或换成能查证的具体说法")
    for m in PROMISE_EXTRA.finditer(allt):
        add("✗", "承诺", f"「{m.group(0)}」：效果不能保证，删掉；退款规则写在报名页，海报上不写成保证")
    u = URGENT.search(allt)
    if u and not cover:
        ask.append(f"「{u.group(0)}」：限时、限量要是真的，到点要撤图或改图")

    checked = re.sub(r"[|｜]", "", "\n".join([p["title"], p["sub"], p["tag"], p["cta"], p["speaker"], *p["points"]]))
    units = number_units(folder, pd)
    found, bad = ck.number_check(checked, units)
    only_facts = {s for s, locs in found if locs and all(str(l).startswith("资料") for l in locs)}
    for m in CLAIM.finditer(zm.nfkc(checked)):
        n = m.group(1).replace(",", "")
        if n in only_facts or n + "%" in only_facts:
            ask.append(f"「{m.group(0).strip()}」：广告里引用的数据要真实、拿得出原始记录（往期名单、报名统计、后台截图），"
                       "被问到要能拿出来；只有一句「我确定有」的，换成能核对的说法或删掉")
    src = zm.nfkc("\n".join(t for _, t in units))
    for m in SMALL_CLAIM.finditer(zm.nfkc(checked)):
        n, unit = m.group(1), m.group(2)
        if int(n) <= 10 and not re.search(rf"(?<![\d.]){n}\s*(?:多|余|\+)?\s*{unit}", src) and m.group(0) not in bad:
            bad.append(m.group(0).strip())
    for s in bad:
        add("✗", "数字", f"{s} 在资料和档案里都找不到。学员人数、通过率、几年经验这类数字要有出处："
            "放进海报文件夹的「资料.md」（本人提供的课程介绍、往期数据），或删掉")
    if p["bg"]:
        ask.append("背景是 AI 生成的：图上标了「AI 生成配图」（visual.json 里 ai_label 为 false 时不标），发布时平台有声明的也请勾选")
    return items, ask, kind, sizes
