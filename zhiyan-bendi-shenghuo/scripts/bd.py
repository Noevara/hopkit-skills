"""小红书本地生活笔记：按商家信息和照片清单写标题、正文、话题标签、团购卖点和拍摄清单。

本机运行：不联网、不调模型、只读你指定的那一个商家信息文件。
出《本地生活笔记.docx》：3 版标题、正文、15 个话题标签、团购卖点 3 条、拍摄清单、合规自查。
店里没写的一律标「待补」，不编菜、不编服务、不编价格。
"""
from __future__ import annotations

import argparse
import hashlib
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

# 打包时 hk_route.py 会放进 scripts/；本仓库里它留在 _common/，
# 这时 HERE/ROOT 会指到 skills/ 而不是本技能目录，find/list 读不到自己的 routes.json。
# 两种放法都照顾一下。
SKILL_ROOT = Path(__file__).resolve().parent.parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (SKILL_ROOT / "references" / "routes.json").is_file():
    hk.HERE, hk.ROOT = SKILL_ROOT, SKILL_ROOT

# ---------- 商家信息 ----------

# 字段：id -> (中文名, 是否必填, 是否可多条)
FIELDS = {
    "name": ("店名", True, False),
    "cat": ("品类", True, False),
    "city": ("城市", False, False),
    "addr": ("地址", True, False),
    "price": ("人均", True, False),
    "hours": ("营业时间", True, False),
    "signature": ("招牌菜/招牌服务", True, True),
    "deals": ("团购套餐", False, True),
    "parking": ("停车", False, False),
    "queue": ("排队", False, False),
    "metro": ("交通", False, False),
    "photos": ("照片清单", False, True),
    "notes": ("备注", False, False),
}
REQUIRED = ["name", "cat", "addr", "price", "hours", "signature"]

ALIASES = {
    "店名": "name", "店": "name", "门店": "name", "店铺": "name", "商家": "name", "商户": "name", "品牌": "name",
    "品类": "cat", "类型": "cat", "菜系": "cat", "业态": "cat", "行业": "cat", "主营": "cat",
    "城市": "city", "所在城市": "city", "城市名": "city",
    "地址": "addr", "门店地址": "addr", "位置": "addr", "详细地址": "addr", "门牌": "addr",
    "人均": "price", "人均消费": "price", "客单价": "price", "人均价格": "price", "价格": "price",
    "营业时间": "hours", "时间": "hours", "营业时段": "hours", "几点到几点": "hours", "开门时间": "hours",
    "招牌菜": "signature", "招牌": "signature", "招牌服务": "signature", "特色": "signature",
    "必点": "signature", "推荐菜": "signature", "主打": "signature", "项目": "signature", "服务项目": "signature",
    "团购套餐": "deals", "套餐": "deals", "团购": "deals", "优惠": "deals", "团购价": "deals", "套餐价": "deals",
    "停车": "parking", "停车位": "parking", "车位": "parking", "停车情况": "parking",
    "排队": "queue", "等位": "queue", "等位时间": "queue", "排队情况": "queue",
    "交通": "metro", "地铁": "metro", "怎么去": "metro", "公交": "metro", "路线": "metro", "周边": "metro",
    "照片清单": "photos", "照片": "photos", "素材": "photos", "图片": "photos", "现有照片": "photos", "已拍": "photos",
    "备注": "notes", "说明": "notes", "注意": "notes", "老板说": "notes", "补充": "notes",
}

SERVICE_WORDS = ("美甲 美睫 美容 美发 理发 按摩 足疗 推拿 spa 洗车 健身 瑜伽 普拉提 摄影 写真 宠物 洗衣 "
                 "修眉 纹身 口腔 牙科 护理").split()


def key_of(s):
    s = re.sub(r"[（(].*?[）)]", "", str(s))
    return re.sub(r"[\s　]", "", s)


def parse_shop(f):
    text = hk.read_text(f)
    shop = {k: "" for k in FIELDS}
    lists = {"signature": [], "deals": [], "photos": []}
    unknown, blank = [], []
    for ln, raw in enumerate(text.splitlines(), 1):
        s = raw.strip()
        if not s or s.startswith("#") or s.startswith("//"):
            continue
        m = re.match(r"^([^：:]{1,12})\s*[：:]\s*(.*)$", s)
        if not m:
            unknown.append((ln, s))
            continue
        k, val = key_of(m.group(1)), m.group(2).strip()
        fid = ALIASES.get(k)
        if not fid:
            unknown.append((ln, s))
            continue
        if not val:
            blank.append((ln, FIELDS[fid][0]))
            continue
        if fid in lists:
            if fid == "deals":
                # 一条套餐一行；一行里用分号隔开的算两个套餐
                parts = [p.strip() for p in re.split(r"[；;]+", val) if p.strip()]
            else:
                parts = [p.strip() for p in re.split(r"[、，,;；/|]+", val) if p.strip()]
            lists[fid].extend(parts)
        else:
            shop[fid] = (shop[fid] + "；" + val) if shop[fid] else val
    for k, v in lists.items():
        shop[k] = v
    return shop, {"unknown": unknown, "blank": blank}


# ---------- 人均 / 营业时间 / 套餐 ----------

def fmt_num(x):
    x = float(x)
    return str(int(x)) if abs(x - int(x)) < 1e-9 else f"{x:g}"


def price_of(s):
    t = re.sub(r"人均|每人|客单价|一位|左右|上下|大约|大概|约", "", str(s))
    t = re.sub(r"[^\d.\-~—–至到]", "", t)
    m = re.fullmatch(r"(\d+(?:\.\d+)?)(?:[-~—–至到](\d+(?:\.\d+)?))?", t)
    if not m:
        return None, "看不出数字，写成「80」或「60-80」"
    a = float(m.group(1))
    b = float(m.group(2)) if m.group(2) else a
    if a <= 0 or b <= 0:
        return None, "得是正数"
    if a > b:
        return None, "前后写反了，小的放前面（比如 60-80）"
    if b > 9999:
        return None, "数字太大，人均写成「80」或「60-80」"
    return (a, b), ""


def ptext(p):
    if not p:
        return "待补"
    a, b = p
    return fmt_num(a) if a == b else f"{fmt_num(a)}-{fmt_num(b)}"


def hours_of(s):
    t = str(s).replace("：", ":").replace("时", ":").replace("点", ":").replace("分", "")
    t = t.replace("半", ":30").replace("—", "-").replace("–", "-").replace("~", "-")
    t = t.replace("至", "-").replace("到", "-")
    t = re.sub(r":{2,}", ":", t)
    if re.search(r"24\s*小时|全天营业|全天", t):
        return [("00:00", "24:00")], ""
    segs, bad = [], []
    for part in re.split(r"[、，,；;/\n]+", t):
        part = part.strip()
        if not part:
            continue
        m = re.search(r"(\d{1,2})(?::(\d{1,2}))?\s*-\s*(\d{1,2})(?::(\d{1,2}))?", part)
        if not m:
            bad.append(part)
            continue
        h1, m1 = int(m.group(1)), int(m.group(2) or 0)
        h2, m2 = int(m.group(3)), int(m.group(4) or 0)
        if not (0 <= h1 <= 24 and 0 <= h2 <= 24 and 0 <= m1 < 60 and 0 <= m2 < 60) or (h1, m1) == (h2, m2):
            bad.append(part)
            continue
        segs.append((f"{h1:02d}:{m1:02d}", f"{h2:02d}:{m2:02d}"))
    if not segs:
        return [], "没认出时间段，写成「11:00-22:00」或「11:00-14:00，17:00-21:30」"
    return segs, ("；".join(bad) if bad else "")


def hours_text(segs):
    return "、".join(f"{a}-{b}" for a, b in segs) if segs else "待补"


CN_NUM = {"单": 1, "一": 1, "双": 2, "两": 2, "二": 2, "三": 3, "四": 4, "五": 5,
          "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}


def deal_of(s):
    raw = str(s).strip()
    d = {"raw": raw, "name": "套餐", "price": None, "orig": None, "people": None, "items": [], "use": ""}
    m = re.search(r"(?:原价|门市价|门店价|原售价|价值)\s*[¥￥]?\s*(\d+(?:\.\d+)?)", raw)
    if m:
        d["orig"] = float(m.group(1))
    m = re.search(r"(?:团购价|现价|售价|特价|只要|仅需|团购)\s*[¥￥]?\s*(\d+(?:\.\d+)?)", raw)
    if m:
        d["price"] = float(m.group(1))
    else:
        for mm in re.finditer(r"\d+(?:\.\d+)?", raw):
            v = float(mm.group())
            if d["orig"] is not None and abs(v - d["orig"]) < 1e-9:
                continue
            d["price"] = v
            break
    m = re.search(r"([0-9]+|[单一双两二三四五六七八九十])\s*人", raw)
    if m:
        g = m.group(1)
        d["people"] = int(g) if g.isdigit() else CN_NUM.get(g, 0) or None
    m = re.search(r"(?:含|包括|包含|内含)\s*(.+)$", raw)
    if m:
        d["items"] = [x.strip(" 。.") for x in re.split(r"[、，,;；]+", m.group(1)) if x.strip(" 。.")]
        d["items"] = [x for x in d["items"] if not re.fullmatch(r"\d+\s*人份?", x)]
    m = re.search(r"(周一至周日|周[一二三四五六日末]|法定节假日|节假日|不限时段|全天可用|午市|晚市|仅限[^，。；]{0,12})", raw)
    if m:
        d["use"] = m.group(1)
    first = re.search(r"\d", raw)
    head = raw[:first.start()] if first else raw
    head = re.sub(r"[\s　，,、：:；;\-—·]+$", "", head)
    head = re.sub(r"^(团购|套餐|优惠|特价)\s*[：:]?\s*", "", head)
    if head:
        d["name"] = head
    return d


def discount(d):
    if d["price"] and d["orig"] and d["orig"] > 0:
        return d["price"] / d["orig"]
    return None


def deal_line(d):
    parts = []
    parts.append(f"团购 {fmt_num(d['price'])} 元" if d["price"] is not None else "团购价待补")
    r = discount(d)
    if d["orig"] is not None:
        if r is not None and r >= 1:
            parts.append(f"原价 {fmt_num(d['orig'])} 元（团购不低于原价，需核对）")
        elif r is not None:
            zhe = r * 10
            zhe = f"{zhe:.1f}".rstrip("0").rstrip(".")
            parts.append(f"原价 {fmt_num(d['orig'])} 元，约 {zhe} 折")
        else:
            parts.append(f"原价 {fmt_num(d['orig'])} 元")
    if d["people"]:
        parts.append(f"{d['people']} 人份")
    if d["items"]:
        parts.append("含" + "、".join(d["items"]))
    else:
        parts.append("含什么待补")
    if d["use"]:
        parts.append(f"使用时间：{d['use']}")
    return "，".join(parts)


# ---------- 宣传用语 ----------

ADV_LIMIT = "广告法第九条：不能用「国家级」「最高级」「最佳」这类极限用语，删掉或换成具体事实（几个人、多少钱、多久）"
ADV_FUNC = "普通餐饮和服务不能写治疗、预防疾病、减肥这类功效，删掉"
ADV_SHARE = "平台不允许「转发」「集赞」「助力」换东西，删掉"
ADV_OUT = "笔记里不能留微信、二维码、手机号，也别让人去别的平台；要联系走平台内"
ADV_DEAL = "「价值」「立省」「白送」要能对上门店原价，对不上算价格欺诈；直接写原价和团购价"

PATTERNS = [
    ("极限词", r"最(?!近|后|初|终)", "✘", ADV_LIMIT),
    ("极限词", r"第一(?!次|步|天|眼)", "✘", ADV_LIMIT),
    ("极限词", r"顶级|顶尖|极致|唯一|独家|首选|王牌|冠军|国家级|世界级|史无前例|空前绝后|绝无仅有|万能|天花板|全网最低", "✘", ADV_LIMIT),
    ("极限词", r"100\s*%|百分之百|绝对|永久|终身", "✘", ADV_LIMIT),
    ("功效承诺", r"治疗|治愈|根治|疗效|药效|防癌|抗癌|降血压|降血糖|降血脂|排毒|增强免疫|提高免疫|保健功效|祛斑|美白|抗衰|消炎|减肥|瘦身", "✘", ADV_FUNC),
    ("诱导分享", r"转发|集赞|点赞送|分享到朋友圈|邀请好友|助力|进群领|关注领|抽奖", "✘", ADV_SHARE),
    ("站外导流", r"微信|加\s*V|加v|vx|VX|公众号|二维码|私信我|淘宝|抖音号|小红书号|QQ|(?<!\d)1[3-9]\d{9}(?!\d)", "✘", ADV_OUT),
    ("夸大团购", r"价值\s*\d|立省|白送|不限量|随便吃|免费吃|史上|超值|白菜价|骨折价", "⚠", ADV_DEAL),
]


def scan(text, where=""):
    hits, seen = [], set()
    for rule, pat, level, adv in PATTERNS:
        for m in re.finditer(pat, text):
            word = m.group(0)
            k = (rule, word, where)
            if k in seen:
                continue
            seen.add(k)
            ctx = text[max(0, m.start() - 6): m.end() + 6].replace("\n", " ")
            hits.append({"rule": rule, "word": word, "where": where, "level": level,
                         "adv": adv, "ctx": ctx})
    return hits


SOFTEN = [
    (r"价值\s*(?=\d)", "原价"),
    (r"最(?!近|后|初|终)", ""),
    (r"第一(?!次|步|天|眼)", ""),
    (r"顶级|顶尖|极致|唯一|独家|首选|王牌|冠军|国家级|世界级|万能|天花板|全网最低", ""),
    (r"100\s*%|百分之百|绝对|永久|终身", ""),
    (r"超值|白菜价|骨折价", "便宜"),
    (r"治疗|治愈|根治|药效|疗效|祛斑|美白|抗衰|消炎", ""),
    (r"减肥|瘦身|排毒", ""),
]


def soften(s):
    """把商家原话里的极限词、功效词换掉，返回 (新文本, [(原词, 新词)])"""
    out, changes = str(s), []
    for pat, rep in SOFTEN:
        for m in re.finditer(pat, out):
            changes.append((m.group(0), rep))
    if changes:
        for pat, rep in SOFTEN:
            out = re.sub(pat, rep, out)
        out = re.sub(r"\s{2,}", " ", out).strip()
    return out, changes


# ---------- 文字工具 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    gap = max(0, n - dw(s))
    return " " * gap + s if right else s + " " * gap


def wrap(s, w):
    out, cur, cw = [], "", 0
    for ch in str(s):
        cwid = 2 if unicodedata.east_asian_width(ch) in "WF" else 1
        if cw + cwid > w and cur:
            out.append(cur)
            cur, cw = "", 0
        cur += ch
        cw += cwid
    out.append(cur)
    return out or [""]


def print_table(head, rows, widths):
    lines = [list(head)] + [[str(c) for c in r] for r in rows]
    for idx, r in enumerate(lines):
        cells = [wrap(c, widths[j]) for j, c in enumerate(r)]
        for k in range(max(len(x) for x in cells)):
            print("  ".join(pad(x[k] if k < len(x) else "", widths[j])
                            for j, x in enumerate(cells)).rstrip())
        if idx == 0:
            print("  ".join("-" * w for w in widths))


def size_of(text):
    return len(re.sub(r"\s", "", text))


def is_service(cat):
    return any(w in str(cat) for w in SERVICE_WORDS)


def district_of(addr, city=""):
    a = str(addr)
    if city and a.startswith(city):
        a = a[len(city):]
    m = re.search(r"([一-龥]{2,3}区)", a)
    if not m:
        return ""
    return re.sub(r"^[市省]", "", m.group(1))


def stable_pick(seq, key):
    if not seq:
        return None
    h = int(hashlib.md5(str(key).encode("utf-8")).hexdigest(), 16)
    return seq[h % len(seq)]


# ---------- 标题 ----------

def make_titles(sh, city, p):
    name, cat, sig = sh["name"], sh["cat"], sh["signature"]
    pt = ptext(p) if p else ""
    s1 = sig[0] if sig else ""
    out = []

    def add(t):
        t = re.sub(r"\s+", "", str(t))
        t = re.sub(r"([｜|])\1+", r"\1", t)
        t = t.strip("｜|")
        if t and 5 <= len(t) <= 20 and t not in out:
            out.append(t)

    if p:
        if city and cat:
            add(f"{city}{cat}｜{name}人均{pt}")
        if cat:
            add(f"{name}｜人均{pt}的{cat}")
        add(f"人均{pt}｜{name}{cat}")
    if s1:
        add(f"探店｜{name}·{s1}是招牌")
        add(f"{name}：{s1}，人均{pt}" if p else f"{name}：{s1}是招牌")
    if city and cat:
        add(f"{city}{cat}探店：{name}")
    if city:
        add(f"{city}探店｜{name}{cat}")
    if cat:
        add(f"{cat}探店｜{name}")
    add(f"{name}｜{cat}")

    short = re.sub(r"[（(].*?[）)]", "", name)
    if len(short) > 15:
        short = short[:15] + "…"
    for t in (f"探店｜{short}", f"{city}{cat}探店" if city and cat else f"{cat}探店",
              f"人均{pt}的{cat}" if p and cat else "本地生活探店笔记",
              "同城探店｜本地生活笔记", "探店笔记｜本地生活"):
        if len(out) < 3:
            add(t)
    return out[:3]


# ---------- 正文 ----------

def build_body(sh, city, p, budget, food):
    name, cat, sig = sh["name"], sh["cat"], sh["signature"]
    pt = ptext(p) if p else "待补"
    dist = district_of(sh["addr"], city)
    place = f"{city}{dist}" if city and dist else (dist or city or "")
    eat_verb = "吃" if food else "做"
    noun = "招牌菜" if food else "主推项目"
    noun2 = "招牌上" if food else "项目单上"
    pick = "点单" if food else "选项目"
    this = f"{place}这家{cat}" if (place and cat) else (f"这家{cat}" if cat else "这家店")
    at = f"{name}在{place}" if place else name

    sig1 = sig[0] if sig else ""
    opens = []
    if sig1 and p and cat:
        opens = [
            f"{this}，人均 {pt}，招牌是{sig1}。地址、营业时间、怎么点都整理在下面。",
            f"{at}，做{cat}，人均 {pt}，{sig1}写在招牌上。第一次去先看这篇。",
            f"想在{city or place or '附近'}{eat_verb}{cat}的话，{name}可以记一下：人均 {pt}，招牌是{sig1}。",
        ]
    elif p and cat:
        opens = [
            f"{this}，人均 {pt}。地址和营业时间整理在下面。",
            f"{at}，做{cat}，人均 {pt}。去之前可以先看这几条。",
        ]
    elif p:
        opens = [f"{at}，人均 {pt}。地址、营业时间、怎么去都放在下面。"]
    else:
        opens = [f"{at}，人均待补。先把地址、营业时间、怎么点列清楚。"]
    open_line = [stable_pick(opens, name)]
    if sig:
        open_line.append(f"{noun2}写的是{'、'.join(sig[:3])}，{pick}可以先从这里下手。")
    else:
        open_line.append(f"{noun}待补，问清楚再写进笔记。")

    route = ["【怎么去】"]
    if sh["addr"]:
        route.append(f"导航搜「{name}」，地址：{sh['addr']}。")
    else:
        route.append("地址待补：先问清门牌号再发。")
    if sh["metro"]:
        route.append(f"交通：{sh['metro']}。")
    if sh["parking"]:
        route.append(f"停车：{sh['parking']}。")
    elif sh["addr"]:
        route.append("停车方不方便商家没写，开车的话提前问一句。")

    eat = ["【必点】"]
    if sig:
        try_verb = "点" if food else "试"
        for d in sig[:3]:
            eat.append(f"· {d}：{noun2}写的，第一次来先{try_verb}这个。")
        if len(sig) > 3:
            eat.append(f"{noun2}还有{'、'.join(sig[3:6])}，人多可以一起点。")
    else:
        eat.append(f"{noun}待补：商家信息里没写，问清楚再补。")

    avoid = ["【避坑】"]
    bullets = []
    segs = sh.get("_hours") or []
    if len(segs) >= 2:
        bullets.append(f"中间 {segs[0][1]}-{segs[1][0]} 不营业，下午去会扑空。")
    if sh["queue"]:
        bullets.append(f"等位：{sh['queue']}。")
    if p and budget and p[0] > budget:
        bullets.append(f"人均 {pt}，比 {fmt_num(budget)} 的预算高，想省就先看团购，或者少点一个。")
    if sh["deals"]:
        bullets.append("团购先看使用时间：周末、节假日能不能用，能不能和店里活动叠加，下单页看清楚了再买。")
    if not sh["queue"]:
        bullets.append("要不要等位商家没写，饭点去之前先问一句。")
    if p and p[0] >= 120 and not sh["deals"]:
        bullets.append(f"人均 {pt} 不算低，点单前先看菜单价目。")
    if not bullets:
        bullets.append("商家信息里没写排队和停车，去之前打电话问一下。")
    avoid += ["· " + b for b in bullets[:3]]

    who = ["【适合谁】"]
    if p:
        lo = p[0]
        if food:
            fit = ("工作日午餐、一个人来吃、两三个人随便吃点" if lo <= 50
                   else "朋友小聚、下班吃饭、两三个人" if lo <= 120
                   else "请客、带长辈、纪念日")
        else:
            fit = ("日常做项目、一个人来" if lo <= 100 else "周末犒劳自己、两个人一起")
        who.append(f"人均 {pt}，适合{fit}。")
        if budget and p[0] > budget:
            who.append(f"预算卡在 {fmt_num(budget)} 的话，先看团购再决定。")
        elif food:
            who.append("人多的话先问能不能订位，比到店等省事。")
        else:
            who.append("项目多的话先问清时长和价格，别到店再加。")
    else:
        who.append("人均待补，按自己的人数和预算定。")

    deal_b = ["【团购】"]
    points = deal_points(sh, p)
    real = [t for t in points if not t.startswith("待补")]
    if real:
        deal_b += ["· " + t for t in real]
    else:
        deal_b = []

    photo_b = (["【拍照】", "门头横着拍，把招牌和门脸一起拍进去；菜趁热拍，别开美颜；菜单正对拍平，价格要能看清。"]
               if food else
               ["【拍照】", "门头横着拍，把招牌和门脸一起拍进去；做完的效果趁自然光拍，别开重度美颜；价目表正对拍平，价格要能看清。"])

    end_b = ["以上按商家给的信息整理，价格和营业时间以门店当天为准。去之前收藏一下，评论区可以问。"]

    blocks = [open_line, route, eat, avoid, who, deal_b, photo_b, end_b]
    on = [True, True, True, True, True, bool(deal_b), False, False]

    def total(state=None):
        st = on if state is None else state
        return size_of("\n".join("\n".join(blocks[i]) for i in range(len(blocks)) if st[i]))

    for i in (5, 7, 6):  # 团购 → 结尾 → 拍照，能放就放
        if not blocks[i] or on[i]:
            continue
        trial = list(on)
        trial[i] = True
        if total(trial) <= 600:
            on = trial

    extra = ["店里信息以门店当天为准，去之前先看一眼营业时间，别扑空。",
             "缺的地方都标了「待补」，补完再发。",
             "照片按门头、环境、产品、细节、菜单五类拍，每类两三张，九图够用。",
             "团购能不能用、要不要预约，以下单页写的为准，笔记里别写死。",
             "发布前再跑一次 check，标红的改完再发。"]
    fill = []
    if total() < 300:
        for s in extra:
            fill.append(s)
            if total() + size_of("\n".join(fill)) >= 300:
                break
    if fill:
        pos = len(blocks) - 1 if (len(blocks) == 8 and on[7]) else len(blocks)
        blocks.insert(pos, fill)
        on.insert(pos, True)

    # 超了就收：先砍拍照、结尾、团购，再砍必点和避坑的最后一条
    def rebuild():
        return [i for i in range(len(blocks)) if on[i]]

    for i in (6, 7, 5):
        if total() <= 600:
            break
        if blocks[i] and on[i]:
            on[i] = False
    for i in (2, 3):
        while total() > 600 and len(blocks[i]) > 2:
            blocks[i] = blocks[i][:-1]
    if total() > 600 and len(blocks[4]) > 2:
        blocks[4] = blocks[4][:2]
    if total() > 600 and len(blocks[0]) > 1:
        blocks[0] = blocks[0][:1]

    body = "\n".join("\n".join(blocks[i]) for i in rebuild())
    return body, points


# ---------- 团购卖点 ----------

def deal_points(sh, p):
    deals = [deal_of(x) for x in sh["deals"]]
    pts = []
    for d in deals[:3]:
        pts.append(f"{d['name']}：{deal_line(d)}。")
    while len(pts) < 3:
        n = len(deals)
        if n == 0:
            pts.append("待补：商家信息里没给团购套餐，补上套餐名、团购价、原价、含什么、几人份、使用时间。")
        else:
            pts.append(f"待补：商家信息里只有 {n} 个套餐，第 {len(pts) + 1} 条卖点要再补一个套餐（名称、价格、含什么、几人份）。")
    return pts


# ---------- 话题标签 ----------

def make_tags(sh, city, p, food):
    name, cat, sig = sh["name"], sh["cat"], sh["signature"]
    pt = ptext(p) if p else ""
    pool = []

    def add(t):
        t = re.sub(r"[#\s　]+", "", str(t))
        if t and len(t) <= 12 and t not in pool:
            pool.append(t)

    if city:
        add(f"{city}探店")
    if city and cat:
        add(f"{city}{cat}")
    if city:
        add(f"{city}本地生活")
    if city and cat:
        add(f"{city}{cat}推荐")
    if name and len(name) <= 10:
        add(name)
    if cat:
        add(f"{cat}探店")
    if sig and len(sig[0]) <= 6:
        add(sig[0])
    if pt and cat:
        add(f"人均{pt}{cat}")
    add("本地生活笔记")
    add("探店笔记")
    add("同城探店")
    add("周末去哪儿")
    if food:
        add(f"{city}美食" if city else "美食探店")
        add("美食探店")
        add("吃货日常")
    else:
        add(f"{city}生活" if city else "本地生活")
        add("生活服务")
        add("周末放松")
    if sh["deals"]:
        add("团购探店")
    for f in ("探店日记", "好店分享", "本地探店", "日常分享", "城市漫步",
              "小店推荐", "生活碎片", "同城好店", "周末探店", "打卡",
              "本地吃喝", "同城生活", "探店分享"):
        add(f)
    return pool[:15]


# ---------- 拍摄清单 ----------

def shoot_list(sh, food):
    name, sig = sh["name"], sh["signature"]
    n = max(1, min(len(sig), 4)) if sig else 2
    prod = "、".join(sig[:4]) if sig else "招牌产品（待补）"
    if food:
        rows = [
            ["门头", f"招牌全称、门脸、门口街景（{name}）", "站马路斜对面横着拍，招牌灯亮时拍；别只拍一扇门", "2 张"],
            ["环境", "大堂、座位、包间，挑人少的角落", "靠窗自然光，桌面收干净，别拍到别的客人正脸", "3 张"],
            ["产品", f"{prod}，每样一张", "45° 俯拍一张、夹起来或舀一勺一张；趁热拍，别开美颜", f"{n * 2} 张"],
            ["细节", "小料台、餐具、排队牌、招牌菜在菜单上的位置", "贴近拍，侧光，画面留白", "3 张"],
            ["菜单", "菜单页、价目牌、团购核销页", "正对拍平，避开反光，价格要能看清", "2 张"],
        ]
    else:
        rows = [
            ["门头", f"招牌全称、门脸、门口街景（{name}）", "站马路斜对面横着拍，招牌灯亮时拍；别只拍一扇门", "2 张"],
            ["环境", "操作区、休息区、包间", "靠窗自然光，桌面收干净，别拍到别的客人正脸", "3 张"],
            ["产品", f"{prod}，做完的效果每样一张", "自然光下拍，前后对比各一张，别开重度美颜", f"{n * 2} 张"],
            ["细节", "工具消毒、一次性用品、价目表上的项目", "贴近拍，侧光，画面留白", "3 张"],
            ["菜单", "价目表、项目单、团购核销页", "正对拍平，避开反光，价格要能看清", "2 张"],
        ]
    have = []
    for r in rows:
        for ph in sh["photos"]:
            if r[0] in ph:
                have.append(ph)
                break
    note = ""
    if have:
        note = "商家已给的素材：" + "、".join(have) + "。还缺的按表补，别重复拍。"
    else:
        note = "商家还没给照片，五类都按表拍一遍，一共 12 张左右就够发一篇。"
    total = sum(int(r[3].split()[0]) for r in rows)
    return rows, note, total


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.2)
        sec.left_margin = sec.right_margin = Cm(2.4)

    def run(self, p, text, size=11, font="宋体", bold=False, color=None):
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor
        r = p.add_run("" if text is None else str(text))
        r.font.name = "Times New Roman"
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        r.font.size = Pt(size)
        r.bold = bold
        if color:
            r.font.color.rgb = RGBColor(*color)
        return r

    def p(self, text="", size=11, font="宋体", bold=False, center=False, before=0, after=2, color=None):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.4
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def hint(self, text):
        return self.p(text, 9, color=(120, 120, 120))

    def h(self, text, size=13):
        q = self.p(text, size, "黑体", True, before=10, after=4)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths, size=9.5):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(r):
                c = t.cell(i, j)
                c.width = Cm(widths[j])
                c.paragraphs[0].text = ""
                self.run(c.paragraphs[0], v, size, "黑体" if hd else "宋体", hd)
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p(after=4)
        return t

    def save(self, out):
        self.d.save(str(out))


def need_docx():
    try:
        import docx  # noqa: F401
    except ImportError:
        raise hk.UserError("没装 python-docx：运行 pip install -r requirements.txt")


def note_docx(out, d):
    need_docx()
    doc = Doc()
    sh = d["shop"]
    doc.p("小红书本地生活笔记", 20, "黑体", True, center=True, after=2)
    doc.p(f"{sh['name']}　｜　{sh['cat']}　｜　{d['city'] or '城市待补'}", 10,
          color=(110, 110, 110), center=True, after=10)
    doc.p("按商家信息套模板写的：不联网、不调模型；店里没写的一律标「待补」，没有编菜、编价格。",
          9, color=(110, 110, 110), after=8)

    doc.h("一、标题（3 版，每版 20 字以内）")
    for i, (t, n) in enumerate(d["titles"], 1):
        doc.p(f"{i}. {t}（{n} 字）", 11.5, after=3)

    doc.h("二、正文")
    doc.p(f"共 {d['count']} 字（要求 300–600）", 9, color=(110, 110, 110), after=4)
    for line in d["body"].split("\n"):
        if not line.strip():
            continue
        if line.startswith("【") and line.endswith("】"):
            doc.p(line, 11, "黑体", True, before=6, after=2)
        else:
            doc.p(line, 11, after=3)

    doc.h("三、话题标签（15 个）")
    doc.p(" ".join("#" + t for t in d["tags"]), 11)

    doc.h("四、团购卖点（3 条）")
    for i, t in enumerate(d["points"], 1):
        doc.p(f"{i}. {t}", 11, after=3)

    doc.h("五、拍摄清单")
    doc.table(["类型", "拍什么", "怎么拍", "几张"], d["shot_rows"], [1.8, 5.6, 6.6, 1.6])
    doc.hint(d["shot_note"] + f"　合计约 {d['shot_total']} 张。")

    doc.h("六、合规自查（广告法 + 平台规则）")
    if d["hits"]:
        for h in d["hits"]:
            doc.p(f"{h['level']} {h['rule']}：「{h['word']}」　位置：{h['where'] or '正文'}", 10.5, after=2)
            doc.hint("　改法：" + h["adv"])
    else:
        doc.p("✔ 标题、正文、标签里没有极限词、功效承诺、诱导分享、站外导流。", 10.5)
    if d["changes"]:
        doc.p("已按自己的规矩改掉商家原话里的：", 10.5, before=4)
        for old, new in d["changes"]:
            doc.p(f"· 「{old}」→「{new or '删掉'}」", 10.5, after=2)
    for t in d["alerts"]:
        doc.p("· " + t, 10.5, after=2)

    doc.h("七、发布前")
    for t in d["next_steps"]:
        doc.p("· " + t, 10.5, after=2)

    doc.h("八、商家信息（生成时用的）")
    rows = []
    for k in FIELDS:
        v = sh[k]
        if isinstance(v, list):
            v = "、".join(v)
        rows.append([FIELDS[k][0], v or "待补"])
    doc.table(["项", "内容"], rows, [3.2, 12.0], 9.5)
    if d["missing"]:
        doc.hint("必填还缺：" + "、".join(d["missing"]) + "。补上再跑一次 note。")
    doc.save(out)


# ---------- 命令 ----------

def analyze(sh):
    r = {"missing": [FIELDS[k][0] for k in REQUIRED if not sh[k]]}
    r["price"], r["price_msg"] = (price_of(sh["price"]) if sh["price"] else (None, ""))
    r["hours"], r["hours_msg"] = (hours_of(sh["hours"]) if sh["hours"] else ([], ""))
    r["deals"] = [deal_of(x) for x in sh["deals"]]
    r["hits"] = []
    for k in ("name", "cat", "addr", "price", "hours", "parking", "queue", "metro", "notes"):
        if sh[k]:
            for h in scan(sh[k], FIELDS[k][0]):
                r["hits"].append(h)
    for d in sh["signature"]:
        for h in scan(d, "招牌菜"):
            r["hits"].append(h)
    for d in sh["deals"]:
        for h in scan(d, "团购套餐"):
            r["hits"].append(h)
    return r


def deal_issues(sh, p):
    out = []
    deals = [deal_of(x) for x in sh["deals"]]
    for d in deals:
        name = d["name"]
        r = discount(d)
        if d["price"] is None:
            out.append(("✘", f"{name}：没看到团购价，写成「团购 128 元」"))
        if d["orig"] is not None and r is not None and r >= 1:
            out.append(("✘", f"{name}：团购价 {fmt_num(d['price'])} 元不低于原价 {fmt_num(d['orig'])} 元，前后矛盾，改一处"))
        elif r is not None and r < 0.25:
            out.append(("⚠", f"{name}：团购价只有原价的 {r * 10:.1f} 折，原价要能对上门店菜单，对不上算价格欺诈"))
        if d["people"] is None:
            out.append(("⚠", f"{name}：没写几人份，团购卖点里只能写「人数待补」"))
        if not d["items"]:
            out.append(("⚠", f"{name}：没写含什么，卖点里只能写「含什么待补」"))
        if d["people"] and d["price"] and p:
            per = d["price"] / d["people"]
            if per > p[0] * 2:
                out.append(("⚠", f"{name}：折下来每人 {fmt_num(round(per, 1))} 元，是门店人均 {ptext(p)} 的两倍多，确认人数和价格"))
            elif per < p[0] * 0.3:
                out.append(("⚠", f"{name}：折下来每人 {fmt_num(round(per, 1))} 元，远低于门店人均 {ptext(p)}，确认是不是只含部分菜品"))
    if deals and not any(deal_of(x)["use"] for x in sh["deals"]):
        out.append(("⚠", "套餐都没写使用时间（周末、节假日能不能用、要不要预约），下单页看清楚再买"))
    return out


def cmd_check(a):
    f = hk.need_file(a.shop, ".txt", ".md")
    sh, meta = parse_shop(f)
    r = analyze(sh)
    items = []
    for k in FIELDS:
        v = sh[k]
        if isinstance(v, list) and v:
            items.append(f"{FIELDS[k][0]} {len(v)} 个")
        elif isinstance(v, str) and v:
            items.append(FIELDS[k][0])
    print(f"读商家信息：{f.name}")
    print(f"认出 {len(items)} 项：" + "、".join(items))
    if meta["unknown"]:
        print(f"有 {len(meta['unknown'])} 行没认出来（键名不在表里，或者没写冒号），跳过：")
        for ln, s in meta["unknown"][:6]:
            print(f"  第 {ln} 行：{s[:40]}")

    issues = []
    print("\n一、必填项（6 项：店名、品类、地址、人均、营业时间、招牌菜）")
    for k in REQUIRED:
        ok = bool(sh[k])
        v = sh[k]
        if isinstance(v, list):
            v = "、".join(v)
        print(f"  {'✔' if ok else '✘'} {FIELDS[k][0]}：{v if ok else '没写，笔记里会标「待补」'}")
        if not ok:
            issues.append(("✘", f"必填缺「{FIELDS[k][0]}」"))

    print("\n二、格式")
    if sh["price"]:
        if r["price"]:
            print(f"  ✔ 人均：{ptext(r['price'])} 元" + ("（一个价）" if r["price"][0] == r["price"][1] else "（区间）"))
        else:
            print(f"  ✘ 人均：{sh['price']} —— {r['price_msg']}")
            issues.append(("✘", f"人均格式：{r['price_msg']}"))
    if sh["hours"]:
        if r["hours"]:
            segs = r["hours"]
            extra = f"，{len(segs)} 个时段" if len(segs) > 1 else ""
            if len(segs) >= 2 and segs[0][1] != segs[1][0]:
                extra += f"，中间 {segs[0][1]}-{segs[1][0]} 休息"
            print(f"  ✔ 营业时间：{hours_text(segs)}{extra}")
            if not re.search(r"周[一二三四五六日末]|每天|全年|节假日", sh["hours"]):
                print("  ⚠ 没写周几休息／节假日，笔记里会写「以门店当天为准」")
                issues.append(("⚠", "营业时间没写周几休息"))
        else:
            print(f"  ✘ 营业时间：{sh['hours']} —— {r['hours_msg']}")
            issues.append(("✘", f"营业时间格式：{r['hours_msg']}"))
    if not (sh["price"] and sh["hours"]):
        print("  （人均或营业时间没写，格式没法查）")

    print(f"\n三、团购套餐（{len(r['deals'])} 个）")
    if not r["deals"]:
        print("  ⚠ 没写套餐，团购卖点只能三条都标「待补」")
        issues.append(("⚠", "没写团购套餐"))
    di = deal_issues(sh, r["price"])
    for d in r["deals"]:
        print(f"  · {d['name']}：{deal_line(d)}")
    for level, t in di:
        print(f"  {level} {t}")
        issues.append((level, t))

    print("\n四、宣传用语（广告法 + 平台规则）")
    if r["hits"]:
        for h in r["hits"]:
            print(f"  {h['level']} {h['rule']}「{h['word']}」位置：{h['where']}（…{h['ctx']}…）")
            issues.append((h["level"], f"{h['where']}里的「{h['word']}」"))
    else:
        print("  ✔ 商家信息里没发现极限词、功效承诺、诱导分享、站外导流、夸大团购")

    bad = sum(1 for lv, _ in issues if lv == "✘")
    warn = sum(1 for lv, _ in issues if lv == "⚠")
    print(f"\n五、小结\n  {bad} 处必须改（✘），{warn} 处提醒（⚠）。", end="")
    if bad:
        print("改完再跑一次 check，然后 note。")
    else:
        print("可以直接 note。")
    return 0


def cmd_note(a):
    f = hk.need_file(a.shop, ".txt", ".md")
    sh, meta = parse_shop(f)
    r = analyze(sh)
    city = (a.city or sh["city"] or "").strip()
    if a.city and sh["city"] and a.city.strip() != sh["city"].strip():
        print(f"提示：--city 写的是 {a.city}，商家信息里是 {sh['city']}，按 --city 算。")
    if not city:
        print("提示：没给城市，标题和标签里会省掉城市；加 --city 上海 更贴同城流量。")
    if a.budget is not None and a.budget <= 0:
        raise hk.UserError("--budget 得是正数，比如 80")

    p = r["price"]
    sh["_hours"] = r["hours"]
    food = not is_service(sh["cat"])

    # 商家原话里有极限词、功效词的，写进笔记前先换掉，别把违规说法照抄进标题和正文
    changes = []
    kept = []
    for s in sh["signature"]:
        if any(h["rule"] == "功效承诺" for h in scan(s, "招牌菜")):
            changes.append((s, "整条删掉（涉及功效，不能写）"))
            continue
        new, _ = soften(s)
        if new != s:
            changes.append((s, new))
        kept.append(new)
    sh["signature"] = kept
    for i, s in enumerate(list(sh["deals"])):
        new, _ = soften(s)
        if new != s:
            changes.append((s, new))
        sh["deals"][i] = new

    body, points = build_body(sh, city, p, a.budget, food)
    titles = [(t, len(t)) for t in make_titles(sh, city, p)]
    tags = make_tags(sh, city, p, food)
    shot_rows, shot_note, shot_total = shoot_list(sh, food)

    note_text = " ".join(t for t, _ in titles) + "\n" + body + "\n" + " ".join("#" + t for t in tags)
    hits = scan(note_text, "笔记正文")

    alerts = []
    if any(d["orig"] is not None for d in r["deals"]):
        alerts.append("原价要能对上门店菜单或价目表，对不上算价格欺诈；折扣按真实原价算。")
    if r["deals"]:
        alerts.append("团购能不能用、要不要预约，以平台下单页为准，笔记里别写死。")
    if sh["notes"] and scan(sh["notes"], "备注"):
        alerts.append("商家备注里的话没写进笔记（里面有平台不让写的说法），要用就按上面的改法改。")
    if not sh["photos"]:
        alerts.append("照片清单没给，按第五部分拍，五类都拍一遍。")

    next_steps = [
        "配图、修图 → hopkit-imagegen（收费，先报价）",
        "门店海报、团购图 → hopkit-social-poster（免费，本机出图）",
        "发布前查违规 → hopkit-publish-check（免费，本机查）",
    ]

    out = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(out / "本地生活笔记.docx")
    data = {"shop": sh, "city": city, "titles": titles, "body": body, "count": size_of(body),
            "tags": tags, "points": points, "shot_rows": shot_rows, "shot_note": shot_note,
            "shot_total": shot_total, "hits": hits, "changes": changes, "alerts": alerts,
            "next_steps": next_steps, "missing": r["missing"]}
    note_docx(out, data)

    # ---- 打印 ----
    print(f"读商家信息：{f.name}（{sh['name']}｜{sh['cat']}｜{city or '城市待补'}）")
    if r["missing"]:
        print("必填还缺：" + "、".join(r["missing"]) + "（笔记里标了「待补」）")
    bad = sum(1 for lv, _ in deal_issues(sh, p) if lv == "✘")
    if bad:
        print(f"团购套餐有 {bad} 处矛盾，先跑 check 看看。")

    print("\n一、标题（3 版，≤20 字）")
    for i, (t, n) in enumerate(titles, 1):
        print(f"  {i}. {t}（{n} 字）")

    print(f"\n二、正文（{size_of(body)} 字，300-600）")
    for line in body.split("\n"):
        print("  " + line)

    print(f"\n三、话题标签（{len(tags)} 个）")
    print("  " + " ".join("#" + t for t in tags))

    print("\n四、团购卖点（3 条）")
    for i, t in enumerate(points, 1):
        print(f"  {i}. {t}")

    print(f"\n五、拍摄清单（{shot_total} 张）")
    print_table(["类型", "拍什么", "怎么拍", "几张"], shot_rows, [6, 30, 38, 6])
    print("  " + shot_note)

    print("\n六、合规自查")
    if hits:
        for h in hits:
            print(f"  {h['level']} {h['rule']}「{h['word']}」位置：{h['where']}")
    else:
        print("  ✔ 标题、正文、标签里没有极限词、功效承诺、诱导分享、站外导流")
    if changes:
        print("  已改：")
        for old, new in changes:
            print(f"    · 「{old}」→「{new or '删掉'}」")
    for t in alerts:
        print("  ⚠ " + t)

    print(f"\n七、已存：{out}")
    print("接着可以：")
    for t in next_steps:
        print("  · " + t)
    return 0


SAMPLE = """# 商家信息示例：店名、地址、菜名、价格都是编的，只用来试 note / check
# 格式是一行一条「键：值」，键名见 SKILL.md
店名：山野小馆
品类：川菜
城市：上海
地址：静安区愚园路 288 号 1 楼（江苏路地铁站 2 号口步行 6 分钟）
人均：80
营业时间：11:00-14:00，17:00-21:30
招牌菜：水煮鱼、口水鸡、红糖糍粑
团购套餐：双人套餐 168 元，原价 158 元，含水煮鱼、口水鸡、两碗米饭
团购套餐：四人套餐 298 元，原价 398 元，含水煮鱼、口水鸡、毛血旺、红糖糍粑
停车：门口 3 个车位，晚市基本停满，建议地铁
排队：工作日中午不用等，周五周六晚市大概等 20 分钟
照片清单：门头 2 张、环境 3 张、产品 5 张、菜单 2 张
备注：老板说自己是全城最好吃的川菜，想写进标题
"""


def cmd_sample(a):
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "商家示例.txt")
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"已存：{out}")
    print("这份示例故意留了 2 处问题，用来试 check 能不能找出来：")
    print("  · 双人套餐团购价 168 元，比原价 158 元还高，前后矛盾")
    print("  · 备注里「全城最好吃」是广告法极限词，笔记里不会照抄")
    print("\n接着跑：check 商家示例.txt　和　note --shop 商家示例.txt --city 上海 --budget 80")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写 Word 笔记")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不调模型、不用 Key，只读你给的那一个商家信息文件。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="bd.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("note", help="按商家信息写笔记，出 Word")
    c.add_argument("--shop", required=True, help="商家信息 .txt（键：值，每行一条）")
    c.add_argument("--city", help="城市（商家信息里没写时用）")
    c.add_argument("--budget", type=float, help="人均预算，用来判断适不适合")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="查必填缺项、人均/营业时间格式、套餐价格矛盾、宣传用语")
    c.add_argument("shop")
    c = s.add_parser("sample", help="出一份示例商家信息")
    c.add_argument("--out")
    return hk.run(p, {"note": cmd_note, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
