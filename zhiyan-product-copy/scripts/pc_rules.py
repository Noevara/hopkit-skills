"""产品文案·带货文案：读商品资料（名称、价格、规格、卖点、售后），核对商品标题长度和堆词、详情页文案的极限词、按品类不能说的功效、价格和资料对不上、资料里没有的数字、卖点漏写、售后说法前后不一。"""
from __future__ import annotations

import re

import hk_route as hk

# 广告法：绝对化用语
EXTREME = (r"(全网|全国|全球|行业|业内|史上|销量|全平台|同类)(第一|最)",
           r"最(好|佳|强|优|全|权威|专业|有效|便宜|低价|低|先进|划算|好用|好吃|好看|实惠|舒服|耐用|安全)(?![^，。！？\n]{0,4}(之一|的时候|的办法是|的方式是))",
           r"(唯一|顶级|极致|国家级|万能|绝无仅有|史无前例|顶配)(?!的?(方法|选择|办法)是)",
           r"100\s*[%％]\s*(有效|成功|保证|纯|天然|无添加)",
           r"首个|首家|独家|王牌|领先|NO\.?\s?1\b|TOP\s?1\b|第一品牌|全网最低|史上最低|零风险|无副作用|假一赔万|驰名商标|质量免检|特供|专供")
# 不分品类都不能说的
EFFECT_ALL = re.compile(r"治疗|治愈|根治|药到病除|疗效|抗癌|防癌|降血压|降血糖|降血脂|降三高|替代药物|处方|医用级|医美级|药妆")
# 按品类再查
EFFECT = {
    "食品": (re.compile(r"消炎|杀菌|提高免疫力|增强免疫力|减肥|减重|燃脂|瘦身|排毒|抗衰老|延缓衰老|补肾|壮阳|养胃|护肝|助眠|安神|保健|调理|美容养颜|丰胸|长高"),
             "普通食品不能说保健、治病、减肥的功能，只写口味、原料、产地、吃法"),
    "化妆品": (re.compile(r"美白|祛斑|淡斑|祛痘|消痘|生发|防脱|丰胸|消炎|抗敏|脱敏|杀菌|抑菌|修复受损|激素|干细胞|基因|纳米级|无刺激|零刺激"),
              "美白祛斑、防脱生发要特殊化妆品注册证；祛痘、消炎、抗敏是医疗用语，普通化妆品都不能说；写「保湿」「清洁」这类备案过的功效"),
    "保健品": (re.compile(r"包治|根治|治愈|立竿见影|无效退款|永不复发|神效|特效"),
              "保健食品只能说注册、备案的那一两项功能，还要写「本品不能代替药物」"),
    "母婴": (re.compile(r"最接近母乳|母乳化|替代母乳|母乳替代|益智|促进大脑|增强智力|长高|防近视"),
            "婴幼儿配方奶粉不许说接近母乳、替代母乳；母婴用品不能暗示益智、长高、防近视"),
    "服装": (re.compile(r"抗菌|抑菌|杀菌|除螨|防螨|远红外|负离子|理疗|保健"),
            "抗菌、除螨、负离子要有检测报告，写清楚检测机构和条件；理疗、保健不能说"),
    "家电": (re.compile(r"零辐射|无辐射|除菌率\s*100|杀菌率\s*100|军工级|航天级|医疗级|治疗"),
            "除菌率、能耗要有检测报告，写清楚条件；零辐射、军工级这类说法不要写"),
    "日用": (re.compile(r"抗菌|抑菌|杀菌|除菌|除螨|无毒|零甲醛|无甲醛|食品级"),
            "抗菌、零甲醛、食品级要有检测报告或标准号，写清楚依据"),
}
KIND_OF = (("保健品", r"保健|蓝帽|营养补充|膳食补充|维生素|鱼油|益生菌|蛋白粉|钙片"),
           ("母婴", r"母婴|婴儿|宝宝|儿童|奶粉|纸尿裤|奶瓶|辅食"),
           ("化妆品", r"化妆|护肤|面霜|面膜|精华|乳液|爽肤水|洗面奶|防晒|口红|粉底|洗发|沐浴|身体乳|彩妆|香水|美妆"),
           ("食品", r"食品|零食|茶|咖啡|酒|饮料|水果|生鲜|肉|米|面|油|调料|坚果|糕点|蜂蜜|特产|牛奶|酸奶"),
           ("服装", r"服装|衣|裤|裙|鞋|袜|帽|围巾|手套|内衣|睡衣|床品|四件套|被子|枕头|毛巾"),
           ("家电", r"家电|电器|吹风机|充电|手机|耳机|电脑|数码|空调|冰箱|洗衣机|净化器|加湿器|电饭煲|风扇|台灯"),
           ("日用", r"日用|收纳|厨具|锅|碗|杯|清洁|洗衣液|纸巾|家居|文具|玩具|宠物"))
DIVERT = re.compile(r"微信|vx|VX|wx|WX|加我|私我|私信我|二维码|线下交易|私下交易|转账给我|拍下改价|联系客服改价")
FAKE = re.compile(r"(最后|仅剩|只剩)\s*\d+\s*(单|件|份|个)|错过(再)?等一年|亏本|赔本|跳楼价|清仓价|厂家直销价|出厂价|成本价|"
                  r"今天(不买|错过)|过了今天|销量(破|超)\s*\d+\s*万|万人(好评|回购)|好评率\s*\d+")
COPYCAT = re.compile(r"([一-鿿A-Za-z]{2,6})(同款|平替|代工厂|原单|尾单|大牌)|(明星|网红|大牌|专柜|奢侈品)(同款|平替|代工)|(?:同|原)厂(?:出品|货)")
PRICE = re.compile(r"(\d+(?:\.\d+)?)\s*(?:元|块)(?!钱以)|[¥￥]\s*(\d+(?:\.\d+)?)")
UNIT_NUM = re.compile(r"(\d+(?:\.\d+)?)\s*(毫安|mAh|ml|mL|ML|毫升|升|L\b|g\b|克|千克|kg|KG|斤|cm|厘米|mm|毫米|米|寸|英寸|小时|分钟|天|年|W\b|瓦|V\b|伏|%|％|层|支|片|粒|袋|只|码|度)")
AFTER = re.compile(r"七天无理由|7\s*天无理由|无理由退换|运费险|包邮|顺丰|假一赔[一-鿿\d]+|坏单包赔|坏果包赔|破损包赔|过敏包退|终身保修|保修\s*\d+\s*年|\d+\s*天(?:内)?发货|\d+\s*小时(?:内)?发货|闪电退款|极速退款")
AFTER_KEY = ("无理由", "运费险", "包邮", "顺丰", "假一赔", "包赔", "过敏", "保修", "发货", "退款")
PLACE = re.compile(r"×{2,}|[xX]{2,}|_{3,}|某某|【待[^】]{0,10}】|（(?:品牌|产品|店名|价格|规格)）")
SYMBOL = re.compile(r"[★☆♥❤✔✘▲△●○◆◇■□【】!！?？~～|｜/\\]")
KEYS = {"名称": "name", "商品": "name", "商品名": "name", "品名": "name", "品类": "kind", "类目": "kind", "类别": "kind",
        "价格": "price", "到手价": "price", "售价": "price", "活动价": "price", "原价": "orig", "日常价": "orig", "划线价": "orig",
        "规格": "spec", "参数": "spec", "尺寸": "spec", "材质": "material", "成分": "material", "配料": "material", "面料": "material",
        "产地": "origin", "适合": "fit", "适合谁": "fit", "适用": "fit", "人群": "fit", "不适合": "unfit", "不适合谁": "unfit",
        "卖点": "points", "售后": "after", "发货": "ship", "保质期": "shelf", "资质": "cert", "证书": "cert", "备案": "cert", "品牌": "brand"}
TITLE_MAX = {"淘宝": 60, "天猫": 60, "拼多多": 60, "抖店": 60, "抖音": 60, "快手": 60, "小红书": 40}


def chars(s):
    return len(re.sub(r"\s", "", s))


def title_len(s):
    """淘宝、拼多多后台：汉字和全角符号算 2，字母、数字、半角符号算 1"""
    return sum(1 if ord(c) < 128 else 2 for c in s.strip())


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


def guess_kind(text):
    for k, pat in KIND_OF:
        if re.search(pat, text or ""):
            return k
    return ""


def norm_kind(k):
    k = (k or "").strip()
    if not k:
        return ""
    for name, _ in KIND_OF:
        if name in k or k in name:
            return name
    return guess_kind(k)


def read_info(text):
    """商品资料：「键：值」一行一个；卖点可以写成「卖点：」下面一行一个「- 」"""
    info = {"points": [], "raw": text}
    cur = None
    for line in text.splitlines():
        s = line.strip()
        if not s or s.startswith("#") and not re.match(r"^#+\s*\S+\s*[:：]", s):
            cur = None if not s else cur
            continue
        s = re.sub(r"^#+\s*", "", s)
        m = re.match(r"^[-*•]\s*(.+)$", s) or re.match(r"^\d+[.、)）]\s*(.+)$", s)
        if m and cur:
            if cur == "points":
                info["points"].append(m[1].strip())
            else:
                info[cur] = (info.get(cur, "") + "；" + m[1].strip()).strip("；")
            continue
        m = re.match(r"^([一-鿿]{2,4})\s*[:：]\s*(.*)$", s)
        if m and m[1] in KEYS:
            k = KEYS[m[1]]
            v = m[2].strip()
            cur = k
            if k == "points":
                info["points"] += [x.strip() for x in re.split(r"[；;]", v) if x.strip()]
            elif v:
                info[k] = (info.get(k, "") + "；" + v).strip("；") if k in info else v
            continue
        cur = None
    if not info.get("name"):
        raise hk.UserError("商品资料里没写名称；一行一个「名称：…」「价格：…」「卖点：」，示例见 sample")
    info["price_n"] = num(info.get("price"))
    info["orig_n"] = num(info.get("orig"))
    info["kind"] = norm_kind(info.get("kind")) or guess_kind(info["name"] + info.get("kind", ""))
    return info


def check_info(info):
    out = []
    p, o = info["price_n"], info["orig_n"]
    if p is None:
        out.append(("提醒", "资料里没写价格", "文案要报价的话先定好到手价"))
    if p is not None and o is not None and o < p:
        out.append(("✘", f"原价 {money(o)} 比价格 {money(p)} 还低", "核对一下"))
    if p and o and o > p * 5:
        out.append(("提醒", f"原价 {money(o)} 是价格的 {o / p:.0f} 倍",
                    "划线价、「原价」要是真实卖过的价格（一般是前 7 天内的最低成交价）；编一个高原价再打折算价格欺诈"))
    if not info["points"]:
        out.append(("提醒", "资料里没写卖点", "写三五条：用了什么材料、参数多少、解决什么麻烦"))
    if not info.get("spec"):
        out.append(("提醒", "资料里没写规格", "尺寸、容量、重量、颜色这些详情页一定要写"))
    if not info.get("after"):
        out.append(("提醒", "资料里没写售后", "几天无理由退换、有没有运费险、几天发货，文案里要和后台一致"))
    if info["kind"] in ("食品", "保健品") and not info.get("shelf"):
        out.append(("提醒", "食品没写保质期", "保质期、储存方法、生产日期要写"))
    if info["kind"] == "保健品" and not info.get("cert"):
        out.append(("提醒", "保健品没写批准文号", "写上注册号或备案号，功能只写批准的那几项"))
    return out


def check_title(t, platform="淘宝", limit=None, info=None):
    out = []
    n = title_len(t)
    mx = limit or TITLE_MAX.get(platform, 60)
    if not t.strip():
        return [("✘", "标题是空的", "")]
    if n > mx:
        out.append(("✘", f"标题 {n} 个字符，超过 {mx}", f"{platform}后台按汉字 2、字母数字 1 算，最多 {mx}（以后台提示为准）；删掉重复和没人搜的词"))
    elif n < mx * 0.6:
        out.append(("提醒", f"标题 {n} 个字符，还能写 {mx - n} 个", "把品类词、材质、规格、适用人群、使用场景这些买家会搜的词补上"))
    words = re.findall(r"[一-鿿]{2,}", t)
    grams = {}
    flat = "".join(words)
    for i in range(len(flat) - 1):
        g = flat[i:i + 2]
        grams[g] = grams.get(g, 0) + 1
    rep = [g for g, k in grams.items() if k >= 3]
    if rep:
        out.append(("提醒", f"「{'、'.join(rep[:4])}」重复了 3 次以上", "同一个词写几遍不会多被搜到，反而占字数，平台还会判堆砌关键词"))
    sym = sorted(set(SYMBOL.findall(t)))
    if sym:
        out.append(("提醒", f"标题有符号：{' '.join(sym)}", "符号占字数，有的平台不允许；词和词之间空一格就够了"))
    hit = extreme(t)
    if hit:
        out.append(("✘", f"标题有极限词：{'、'.join(hit[:4])}", "广告法不许用绝对化用语"))
    hit = list(dict.fromkeys(m[0] for m in EFFECT_ALL.finditer(t)))
    if hit:
        out.append(("✘", f"标题有疗效用语：{'、'.join(hit[:4])}", "普通商品不能说治病"))
    m = COPYCAT.search(t)
    if m:
        out.append(("✘", f"标题有「{m[0]}」", "写别的品牌的名字加「同款、平替」会被判傍名牌、侵犯商标，平台会下架"))
    if info:
        kind = info.get("kind")
        if kind in EFFECT:
            pat, tip = EFFECT[kind]
            hit = list(dict.fromkeys(m[0] for m in pat.finditer(t)))
            if hit:
                out.append(("✘", f"标题有{kind}不能说的：{'、'.join(hit[:4])}", tip))
    return out


def gram_hit(point, text, n=2):
    p = "".join(re.findall(r"[一-鿿]", point))
    if len(p) < n:
        return 1.0
    gs = {p[i:i + n] for i in range(len(p) - n + 1)}
    nums = re.findall(r"\d+(?:\.\d+)?", point)
    if nums and all(x in text for x in nums):
        return 1.0
    return sum(1 for g in gs if g in text) / len(gs)


def check_copy(text, info=None, kind=None):
    out = []
    body = text
    kind = norm_kind(kind) or (info or {}).get("kind") or guess_kind(text[:200])
    hit = extreme(body)
    if hit:
        out.append(("✘", f"有极限词：{'、'.join(hit[:8])}", "广告法不许说最、第一、顶级、全网最低、国家级、驰名商标；换成具体的数字和对比"))
    hit = list(dict.fromkeys(m[0] for m in EFFECT_ALL.finditer(body)))
    if hit:
        out.append(("✘", f"有疗效用语：{'、'.join(hit[:6])}", "除了药品和医疗器械，什么商品都不能说治病、替代药物"))
    if kind in EFFECT:
        pat, tip = EFFECT[kind]
        hit = list(dict.fromkeys(m[0] for m in pat.finditer(body)))
        if hit:
            out.append(("✘", f"{kind}不能说的：{'、'.join(hit[:6])}", tip))
    elif not kind:
        pat = re.compile("|".join(p.pattern for p, _ in EFFECT.values()))
        hit = list(dict.fromkeys(m[0] for m in pat.finditer(body)))
        if hit:
            out.append(("提醒", f"有功效说法：{'、'.join(hit[:6])}", "看商品是哪一类：食品、化妆品、服装、家电各有不能说的，用 --kind 告诉我品类再查一遍"))
    if kind == "保健品" and not re.search(r"不能代替药物|不能替代药物", body):
        out.append(("✘", "保健食品没写「本品不能代替药物」", "保健食品广告必须写这句"))
    hit = list(dict.fromkeys(m[0] for m in FAKE.finditer(body)))
    if hit:
        out.append(("提醒", f"有制造紧迫、编数据的话：{'、'.join(hit[:6])}", "库存、销量、好评率、出厂价要真实，有截图依据；假装只剩几单、编销量算虚假宣传"))
    m = COPYCAT.search(body)
    if m:
        out.append(("✘", f"有「{m[0]}」", "写别的品牌的名字加「同款、平替、代工厂」会被判傍名牌，明星同款还涉及肖像权"))
    hit = list(dict.fromkeys(m[0] for m in DIVERT.finditer(body)))
    if hit:
        out.append(("提醒", f"有站外导流、私下交易的字眼：{'、'.join(hit[:6])}", "引导加微信、私下转账平台会处罚，买家也没有售后保障"))
    if re.search(r"官方|旗舰|正品授权|品牌授权|授权店", body):
        out.append(("提醒", "写了官方、旗舰、授权", "要有品牌的授权书；不是官方店就别这么写"))
    ph = sorted({m[0] for m in PLACE.finditer(body)})
    if ph:
        out.append(("✘", f"还有没填的地方：{'、'.join(ph[:5])}", ""))
    if info:
        p, o = info["price_n"], info["orig_n"]
        ps = [float(a or b) for a, b in PRICE.findall(body)]
        bad = [x for x in dict.fromkeys(ps) if x not in (p, o) and not re.search(rf"(满|减|券|立减|优惠|省|每天|一天|日均|平均|相当于|单件|每件|一件)\s*{re.escape(money(x))}|{re.escape(money(x))}\s*(元|块)?\s*(券|优惠券|红包)", body)]
        if p is not None and bad:
            out.append(("✘", f"文案里的价（{'、'.join(money(x) for x in bad[:5])}）和资料（价格 {money(p)}" + (f"、原价 {money(o)}" if o else "") + "）对不上",
                        "以后台设置的价格为准；满减、券后价请写清楚怎么算的"))
        src = info["raw"]
        extra = []
        for m in UNIT_NUM.finditer(body):
            v = m[1]
            if not re.search(rf"(?<![\d.]){re.escape(v)}(?![\d.])", src) and v + m[2] not in extra:
                extra.append(v + m[2])
        if extra:
            out.append(("提醒", f"这些数字资料里没有：{'、'.join(extra[:6])}", "参数、时长、百分比要有依据，资料里没有的核对一下是不是写错或编的"))
        miss = [pt for pt in info["points"] if gram_hit(pt, body) < 0.4]
        if miss:
            out.append(("提醒", f"有 {len(miss)} 个卖点没写进去：{'；'.join(x[:16] for x in miss[:3])}", "资料里列的卖点，文案里至少提一句"))
        after = info.get("after", "") + info.get("ship", "")
        said = list(dict.fromkeys(m[0] for m in AFTER.finditer(body)))
        if re.search(r"不支持(七天|7\s*天)?无理由|不退不换|不退换", after) and any("无理由" in x for x in said):
            out.append(("✘", "资料说不支持无理由退换，文案里写了", "以后台的售后设置为准"))
        no = [x for x in said if not any(k in x and k in after for k in AFTER_KEY)] if after else []
        if no:
            out.append(("提醒", f"文案写了「{'、'.join(no[:4])}」，资料的售后里没有", "确认后台真的设置了，答应了做不到会被投诉"))
        if info.get("unfit") and not re.search(r"不适合|不建议|慎用|不推荐|注意", body):
            out.append(("提醒", "资料写了不适合谁，文案里没提", "写一句不适合谁，能少很多退货和差评"))
    n = chars(body)
    if n > 300:
        if not re.search(r"规格|参数|尺寸|容量|重量|净含量|尺码", body):
            out.append(("提醒", "详情页没有规格参数", "加一屏规格表：尺寸、重量、容量、材质、颜色"))
        if not re.search(r"售后|退换|退货|发货|运费险|包邮|保修", body):
            out.append(("提醒", "详情页没写售后和发货", "几天发货、几天无理由、有没有运费险，写在最后一屏"))
        if not re.search(r"适合|不适合|推荐给|适用", body):
            out.append(("提醒", "没写适合谁", "写清楚适合什么人、什么场景用，买家更好判断"))
    return out


def sections(text):
    """按 ## 小标题分屏；没有小标题的按空行分段"""
    rows, cur = [], None
    for line in text.splitlines():
        m = re.match(r"^#{1,3}\s+(.+)$", line.strip())
        if m:
            cur = {"head": m[1].strip(), "lines": []}
            rows.append(cur)
            continue
        if cur is None:
            if not line.strip():
                continue
            cur = {"head": "", "lines": []}
            rows.append(cur)
        cur["lines"].append(line.rstrip())
    out = []
    for r in rows:
        pic = [re.sub(r"^(?:配图|图片|图)\s*[:：]\s*", "", x.strip()) for x in r["lines"] if re.match(r"^\s*(?:配图|图片|图)\s*[:：]", x)]
        txt = "\n".join(x for x in r["lines"] if not re.match(r"^\s*(?:配图|图片|图)\s*[:：]", x)).strip()
        if r["head"] or txt:
            out.append({"head": r["head"], "text": txt, "pic": "；".join(pic)})
    return out
