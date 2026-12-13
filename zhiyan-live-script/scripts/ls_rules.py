"""直播脚本·直播话术：读排品单（商品、价格、分钟、类型），排整场流程、算每个商品几分钟；核对话术里的极限词、功效用语、价格前后对不上、虚假紧迫、导流。"""
from __future__ import annotations

import datetime as dt
import re

import hk_route as hk

# 广告法：绝对化用语
EXTREME = (r"(全网|全国|全球|行业|业内|史上|销量|全平台)(第一|最)",
           r"最(好|佳|强|优|全|权威|专业|有效|便宜|低价|低|先进|划算|好用|好吃|好看|实惠)(?![^，。！？\n]{0,4}(之一|的时候|的办法是|的方式是))",
           r"(唯一|顶级|极致|国家级|万能|绝无仅有|史无前例)(?!的?(方法|选择|办法)是)",
           r"100\s*[%％]\s*(有效|成功|通过|保证|纯|天然)",
           r"首个|首家|独家|王牌|领先|NO\.?\s?1\b|TOP\s?1\b|第一品牌|全网最低|史上最低|零风险|无副作用|假一赔万")
EFFECT = re.compile(r"治疗|治愈|根治|药到病除|疗效|抗癌|防癌|降血压|降血糖|降血脂|消炎|杀菌|抑菌|祛斑|淡斑|美白|祛痘|丰胸|生发|防脱|增高|"
                    r"排毒|燃脂|躺瘦|狂瘦|瘦\d+斤|减肥|减重|医美级|处方|替代药物|提高免疫力|增强免疫力")
# 虚构原价、虚假紧迫
FAKE = re.compile(r"(最后|仅剩|只剩)\s*\d+\s*(单|件|份|个)|(马上|立刻|三秒|3秒)(下架|涨价|恢复原价)|错过(再)?等一年|亏本|赔本|跳楼价|清仓价|"
                  r"今天(不买|错过)|过了今天|原价\s*\d+.{0,6}(今天|现在|直播间)只要")
DIVERT = re.compile(r"微信|vx|VX|wx|WX|加我|私我|私信我|二维码|淘宝|拼多多|京东|闲鱼|线下交易|私下交易|转账给我")
PRICE = re.compile(r"(\d+(?:\.\d+)?)\s*(?:元|块|r\b|R\b)|[¥￥]\s*(\d+(?:\.\d+)?)")
KIND = {"福利": "福利", "引流": "福利", "宠粉": "福利", "秒杀": "福利", "主推": "主推", "利润": "主推", "爆款": "主推", "主打": "主推",
        "常规": "常规", "搭配": "常规", "补充": "常规", "收尾": "收尾", "返场": "收尾"}
# 每类商品默认讲几分钟、怎么讲
TALK = {"福利": (5, "开价前先讲清楚原价和到手价，定好几单、几点开，开之前让大家评论区扣想要的颜色尺码"),
        "主推": (12, "先讲痛点和场景，再上手演示、讲材质做工和参数，讲清楚售后（几天退换、运费险），最后报价、上链接、看库存"),
        "常规": (8, "讲一两个卖点，和前面的商品搭配着讲，适合谁、不适合谁"),
        "收尾": (5, "把今天的商品快速过一遍，报下一场的时间和福利")}
MAX_MIN = 20


def chars(s):
    return len(re.sub(r"\s", "", s))


def extreme(t):
    spans = sorted((m.start(), m.end()) for pat in EXTREME for m in re.finditer(pat, t, re.I))
    merged = []
    for a, b in spans:
        if merged and a < merged[-1][1]:
            merged[-1][1] = max(merged[-1][1], b)
        else:
            merged.append([a, b])
    return list(dict.fromkeys(t[a:b] for a, b in merged))


def num(s):
    m = re.search(r"\d+(?:\.\d+)?", s or "")
    return float(m[0]) if m else None


def money(x):
    return "" if x is None else (f"{x:.0f}" if x == int(x) else f"{x:.2f}".rstrip("0"))


def parse_time(s):
    m = re.fullmatch(r"\s*(\d{1,2})\s*[:：点]\s*(\d{0,2})\s*分?\s*", s or "")
    if not m:
        raise hk.UserError("开播时间写成 20:00")
    h, mi = int(m[1]), int(m[2] or 0)
    if h > 23 or mi > 59:
        raise hk.UserError("开播时间写成 20:00")
    return dt.datetime(2000, 1, 1, h, mi)


def read_items(text):
    """排品单：一行一个商品「名称 | 到手价 | 原价/日常价 | 分钟 | 类型 | 卖点」，后几列可以不写"""
    items = []
    for line in text.splitlines():
        line = line.strip()
        line = re.sub(r"^\s*(?:[-*•]|\d+[.、)）])\s*", "", line)
        if not line or line.startswith("#") or re.fullmatch(r"[|\s:：\-]+", line):
            continue
        cells = [c.strip() for c in line.strip("|").split("|")] if "|" in line else re.split(r"\s{2,}|\t|，|,", line)
        if cells and re.search(r"^(商品|名称|品名)$", cells[0]):
            continue
        cells += [""] * (6 - len(cells))
        name, price, orig, mins, kind, point = cells[:6]
        k = next((v for w, v in KIND.items() if w in kind), "")
        if not k and kind and not re.search(r"\d", kind) and not point:
            point, kind = kind, ""
        items.append({"name": name, "price": num(price), "orig": num(orig), "mins": num(mins), "kind": k, "point": point})
    if not items:
        raise hk.UserError("排品单里没有商品；一行一个：名称 | 到手价 | 原价 | 分钟 | 类型(福利/主推/常规) | 卖点")
    return items


def plan(items, start, total=None, open_min=5, end_min=5):
    """排流程：开场、每个商品（福利款穿插）、收尾；给了总时长就按比例拉伸"""
    for i, it in enumerate(items):
        if not it["kind"]:
            it["kind"] = "福利" if i == 0 else "主推" if it.get("price") and it["price"] >= 100 else "常规"
    fixed = sum(it["mins"] for it in items if it["mins"])
    free = [it for it in items if not it["mins"]]
    base = sum(TALK[it["kind"]][0] for it in free)
    if total:
        room = total - open_min - end_min - fixed
        if room < len(free) * 3 and free:
            raise hk.UserError(f"总时长 {total} 分钟不够：已经写定 {fixed:.0f} 分钟，剩下 {len(free)} 个商品每个至少 3 分钟")
        if room < 0:
            raise hk.UserError(f"总时长 {total} 分钟不够：商品已经写了 {fixed:.0f} 分钟，加上开场收尾 {open_min + end_min} 分钟")
        k = room / base if base else 1
        for it in free:
            it["mins"] = min(MAX_MIN, max(3, round(TALK[it["kind"]][0] * k)))
        diff = total - open_min - end_min - sum(it["mins"] for it in items)
        if free and diff < 0:
            big = max(free, key=lambda x: x["mins"])
            big["mins"] = max(3, big["mins"] + diff)
            diff = 0
        extra = max(0, diff)
        if free and 0 < extra < 5:
            big = max(free, key=lambda x: x["mins"])
            big["mins"] += extra
            extra = 0
    else:
        extra = 0
        for it in free:
            it["mins"] = TALK[it["kind"]][0]
    rows = []
    t = start
    rows.append({"start": t, "mins": open_min, "part": "开场", "name": "", "price": None, "orig": None,
                 "say": "打招呼、报今天的主题和福利、几点开福利款，请大家点关注、点小黄车先看看", "kind": ""})
    t += dt.timedelta(minutes=open_min)
    for i, it in enumerate(items, 1):
        rows.append({"start": t, "mins": it["mins"], "part": f"{i}. {it['kind']}", "name": it["name"], "price": it["price"],
                     "orig": it["orig"], "say": (it["point"] + "；" if it["point"] else "") + TALK[it["kind"]][1], "kind": it["kind"]})
        t += dt.timedelta(minutes=it["mins"])
    if extra:
        rows.append({"start": t, "mins": extra, "part": "返场 / 互动", "name": "", "price": None, "orig": None, "kind": "互动",
                     "say": "卖得好的商品返场再讲一轮、回答评论区的问题、发福袋抽奖；时间多的话可以再加几个商品"})
        t += dt.timedelta(minutes=extra)
    rows.append({"start": t, "mins": end_min, "part": "收尾", "name": "", "price": None, "orig": None, "say": TALK["收尾"][1], "kind": ""})
    t += dt.timedelta(minutes=end_min)
    return rows, t


def check_plan(items, rows):
    out = []
    total = sum(r["mins"] for r in rows)
    kinds = [it["kind"] for it in items]
    if "福利" not in kinds:
        out.append(("提醒", "没有福利款", "开场或者人少的时候放一个低价福利款留人，提前讲好几点开、几单"))
    if kinds and kinds[0] == "主推" and len(items) > 2:
        out.append(("提醒", "第一个就是主推款", "刚开播人少，先用福利款把人留住，人多了再上主推"))
    if total > 60:
        gap, k = 0, 0
        for r in rows:
            gap += r["mins"]
            if r["kind"] in ("福利", "互动"):
                gap = 0
            if gap > 45:
                k += 1
                gap = 0
        if k:
            out.append(("提醒", f"有 {k} 段超过 45 分钟没有福利款", "长直播每 30～45 分钟穿插一个福利款或抽奖，人不容易走"))
    for it in items:
        if it["mins"] and it["mins"] > 25:
            out.append(("提醒", f"「{it['name']}」讲 {it['mins']:.0f} 分钟", "一个商品讲太久人会走，超过 20 分钟的拆成两轮讲"))
        if it["price"] is not None and it["orig"] is not None and it["orig"] < it["price"]:
            out.append(("✘", f"「{it['name']}」原价 {money(it['orig'])} 比到手价 {money(it['price'])} 还低", "核对一下价格"))
        if it["price"] is None:
            out.append(("提醒", f"「{it['name']}」没写到手价", "话术里要报价，先定好"))
        if it["orig"] is not None and it["price"] is not None and it["orig"] > it["price"] * 5:
            out.append(("提醒", f"「{it['name']}」原价 {money(it['orig'])} 是到手价的 {it['orig'] / it['price']:.0f} 倍",
                        "说「原价」的，要是开播前 7 天里实际卖过的最低价；编一个高原价再打折算价格欺诈"))
    names = [it["name"] for it in items]
    dup = sorted({n for n in names if names.count(n) > 1})
    if dup:
        out.append(("提醒", f"商品重复：{'、'.join(dup)}", "返场可以，确认一下是不是写重了"))
    return out


def check_words(text, items=()):
    out = []
    hit = extreme(text)
    if hit:
        out.append(("✘", f"有极限词：{'、'.join(hit[:8])}", "广告法不许说最、第一、顶级、全网最低；直播里说了一样算，换成具体的数字和对比"))
    hit = list(dict.fromkeys(m[0] for m in EFFECT.finditer(text)))
    if hit:
        out.append(("✘", f"有功效、疗效用语：{'、'.join(hit[:6])}", "普通食品、化妆品、日用品不能说治病、减肥、美白（美白要特殊化妆品证），保健品只说批准的功能"))
    hit = list(dict.fromkeys(m[0] for m in FAKE.finditer(text)))
    if hit:
        out.append(("提醒", f"有制造紧迫的话：{'、'.join(hit[:6])}", "库存、限时、原价要和后台一致，假装只剩几单、虚构原价算虚假宣传"))
    hit = list(dict.fromkeys(m[0] for m in DIVERT.finditer(text)))
    if hit:
        out.append(("提醒", f"有站外导流、私下交易的字眼：{'、'.join(hit[:6])}", "直播间引导加微信、私下转账平台会处罚，用户也没有售后保障"))
    for it in items:
        if it.get("price") is None or not it["name"]:
            continue
        for s in re.split(r"[。！？\n]", text):
            if it["name"] in s and re.search(r"到手|只要|价|拍", s):
                ps = [float(a or b) for a, b in PRICE.findall(s)]
                if ps and it["price"] not in ps and (it.get("orig") not in ps):
                    out.append(("✘", f"「{it['name']}」话术里报的价（{'、'.join(money(p) for p in ps)}）和排品单（{money(it['price'])}）对不上", "以后台设置的价格为准，播之前再核对一遍"))
                    break
    if re.search(r"抽奖|福袋|送\d+", text) and not re.search(r"规则|几点|\d+\s*[:：点]\s*\d*|条件|评论|关注", text):
        out.append(("提醒", "有抽奖但没讲规则", "讲清楚几点开、怎么参加、几个名额、什么时候发货，用平台的福袋、抽奖工具"))
    return out
