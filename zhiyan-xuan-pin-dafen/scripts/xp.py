"""电商选品打分：读候选品表（Excel / CSV），按需求、竞争、毛利、复购、物流、合规、供应、内容
8 个维度打分排名，算毛利额、毛利率、保本价（含平台扣点和成本率），出选品评分 Excel 和选品结论
Word。本机算，不联网、不查价、不调模型；表里缺的列给默认值并提示怎么补。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk

# ---------- 8 个维度 ----------
# 权重加起来是 1；每维写清 1 / 3 / 5 分怎么给，factors 和 Excel 的「评分标准」页都用这份。
DIMS = [
    {"k": "需求", "w": 0.20, "src": "搜索量（月）、月销",
     "s5": "月搜索 ≥ 5 万，或月销 ≥ 1000：有人天天在搜、在买",
     "s3": "月搜索 1 万–5 万，或月销 200–999：有需求，不算扎堆",
     "s1": "月搜索 < 1 万且月销 < 200：搜的人少、买的人更少"},
    {"k": "竞争", "w": 0.15, "src": "在售数、头部集中度（前 10 名销量占比）",
     "s5": "在售 ≤ 200 且头部 ≤ 40%：还有空位",
     "s3": "在售 200–2000，或头部 40%–60%：挤得进去，但要做差异化",
     "s1": "在售 > 2000，或头部 > 60%：头部把流量吃完了"},
    {"k": "毛利", "w": 0.20, "src": "售价、成本、运费、平台扣点、成本率",
     "s5": "毛利率 ≥ 30% 且单件毛利 ≥ 30 元：有空间做推广和降价",
     "s3": "毛利率 15%–30%，或单件毛利 10–30 元：能做，但不能烧钱",
     "s1": "毛利率 < 15%、单件毛利 < 10 元，或毛利为负：一单赚不到钱"},
    {"k": "复购", "w": 0.10, "src": "复购率（回购率）",
     "s5": "复购率 ≥ 30%：用完还会买，老客能摊薄流量成本",
     "s3": "复购率 10%–30%：有点回头客",
     "s1": "复购率 < 10%：一锤子买卖，每单都得重新买流量"},
    {"k": "物流", "w": 0.10, "src": "单件重量（kg）、是否易碎",
     "s5": "≤ 0.5kg 且不易碎：运费低、破损少",
     "s3": "0.5–2kg，或者轻但易碎：运费和包装要算进去",
     "s1": "> 2kg，或又重又易碎：运费吃掉毛利，破损退货还扯皮"},
    {"k": "合规", "w": 0.10, "src": "资质要求、认证",
     "s5": "不用资质：普通日用品，上架就能卖",
     "s3": "要普通资质：食品经营、化妆品备案、质检报告，办得到但要时间",
     "s1": "要特殊资质：医疗器械、3C、危化、烟酒、婴配，没证就下架、罚款"},
    {"k": "供应", "w": 0.08, "src": "起订量（MOQ）、账期（天）",
     "s5": "起订 ≤ 100 件且账期 ≥ 15 天：压货少、资金不紧",
     "s3": "起订 100–500 件，或先款后货：首批要压一点货",
     "s1": "起订 > 500 件，或要全款预付：卖不动就砸手里"},
    {"k": "内容", "w": 0.07, "src": "拍摄难度、卖点好不好拍",
     "s5": "好拍：白底图就能说清，卖点一眼看懂（对比、效果、场景）",
     "s3": "一般：要布景、要模特，或者卖点只能靠文字说",
     "s1": "难拍：效果看不见、要演示、要真人体验，图里根本体现不出来"},
]
ORDER = [d["k"] for d in DIMS]

# 平台扣点（按类目和店铺类型会不一样，--fee 可以改）
PLATFORM = {
    "淘宝": 0.01, "天猫": 0.04, "拼多多": 0.006, "抖音": 0.05, "快手": 0.05,
    "京东": 0.05, "1688": 0.02, "小红书": 0.05, "视频号": 0.05, "独立站": 0.03,
}

ALIAS = {
    "品名": ("品名", "商品名", "商品名称", "产品名", "产品名称", "名称", "品"),
    "售价": ("售价", "价格", "单价", "卖价", "零售价", "标价", "售价(元)"),
    "成本": ("成本", "采购成本", "成本价", "进货价", "拿货价", "出厂价", "采购价"),
    "运费": ("运费", "物流费", "快递费", "头程", "运费/件", "单件运费"),
    "月销": ("月销", "月销量", "月销售量", "销量", "月售", "近30天销量"),
    "搜索量": ("搜索量", "月搜索量", "搜索指数", "搜索人气", "搜索热度"),
    "在售数": ("在售数", "在售商品数", "竞品数", "商品数", "在售链接数", "链接数"),
    "头部集中度": ("头部集中度", "集中度", "top10占比", "头部占比", "top10集中度", "头部集中"),
    "复购率": ("复购率", "回购率", "复购", "回购率(30天)"),
    "重量": ("重量", "重量kg", "单件重量", "毛重", "包装重量"),
    "易碎": ("易碎", "是否易碎", "易碎品", "易破损"),
    "资质": ("资质", "资质要求", "认证", "认证要求", "合规", "合规要求", "类目资质"),
    "起订量": ("起订量", "moq", "最小起订", "最小起订量", "起订"),
    "账期": ("账期", "账期天", "付款账期", "结算账期", "账期(天)"),
    "拍摄": ("拍摄", "拍摄难度", "内容难度", "好不好拍", "主图难度", "内容"),
}
# 表里没有这些列时用的默认值，以及怎么补
DEFAULTS = {
    "运费": ("按 0 算", "跨境、大件、易碎一定要补：问货代要首重续重价和包装尺寸"),
    "月销": ("月销按 0 算，需求分只能看搜索量", "从店铺后台导近 30 天销量，或者用生意参谋 / 多多情报通"),
    "搜索量": ("搜索量按 0 算，需求分只能看月销", "用生意参谋、多多情报通、巨量算数查近 30 天搜索人气"),
    "在售数": ("不给分，竞争按 2 分算", "搜同类词看「共 N 件商品」，或者数搜索结果前 5 页"),
    "头部集中度": ("不给分，竞争按 2 分算", "前 10 名销量 ÷ 类目总销量，没有就先估 50%"),
    "复购率": ("不给分，复购按 2 分算", "问供应商、看竞品评价里有没有「第二次买」"),
    "重量": ("不给分，物流按 3 分算", "问供应商要带包装的重量和体积（体积重 = 长×宽×高÷6000）"),
    "易碎": ("按不易碎算", "玻璃、陶瓷、液体、电子屏会破损，要加包装成本和退货率"),
    "资质": ("不给分，合规按 2 分算", "先查这个类目要不要备案、3C、医疗器械许可、食品经营许可"),
    "起订量": ("按 300 件算", "问供应商首批最少多少、能不能混色混码"),
    "账期": ("按先款后货算", "问能不能月结、押几付几、补货要几天"),
    "拍摄": ("内容按 3 分算", "想想主图能不能一眼说清卖点，拍不出来就别做"),
}
BLOCK_WORDS = {"成本率", "毛利率", "毛利额", "保本价", "售价合计", "排名", "总分", "结论"}

VERDICT = {"优先做": "先打样、测主图，跑通再备货",
           "小批量试": "先 50–100 件测点击和退货，不压货",
           "观察": "刚过线，先补数据、看竞品再定",
           "淘汰": "现在这批数据下不划算"}
NEXT = {
    "需求": "查近 30 天搜索趋势，别拿一年里最旺的那个月当常态",
    "竞争": "把前 10 名的主图、价格、评价数抄下来，找出你能不一样的那一点",
    "毛利": "再找两家供应商比价，把运费、包装、退货算进去重算一次",
    "复购": "看竞品评价里有没有「第二次买」，没有就按一锤子买卖算流量成本",
    "物流": "问快递要实际重量和体积重；易碎的加订泡沫、按 3%–5% 算破损率",
    "合规": "查类目要不要备案、3C、检测报告；办不下来直接换品",
    "供应": "问清首批起订量、能不能混色混码、账期和补货周期",
    "内容": "先拍 3 张白底图试试能不能看出卖点，拍不出来就别做",
}

NUM_RE = re.compile(r"^(-?\d+(?:\.\d+)?)\s*(万|w|W|k|K)?\s*(%|％)?$")


def cell(s, width):
    """按显示宽度补齐（中文占两列），超出就用 … 截断"""
    import unicodedata

    def w(t):
        return sum(2 if unicodedata.east_asian_width(ch) in "WF" else 1 for ch in t)

    t = str(s)
    if w(t) > width:
        out = ""
        for ch in t:
            if w(out) + w(ch) > width - 2:
                break
            out += ch
        t = out + "…"
    return t + " " * max(0, width - w(t))


def out_path(o, default):
    return hk.new_path(Path(o).expanduser() if o else Path.cwd() / default)


def num(v, pct=False):
    """'¥1.2万'、'35%'、'1,200'、'45元' 都读成数字；读不出返回 None"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        x, unit, has_pct = float(v), None, False
    else:
        s = str(v).strip().replace(",", "").replace("，", "")
        for junk in ("¥", "￥", "元", "人民币", "RMB", "rmb", "+", "/件"):
            s = s.replace(junk, "")
        s = s.strip()
        if not s:
            return None
        m = NUM_RE.match(s)
        if not m:
            return None
        x, unit, has_pct = float(m.group(1)), m.group(2), bool(m.group(3))
        if unit in ("万", "w", "W"):
            x *= 10000
        elif unit in ("k", "K"):
            x *= 1000
    if has_pct:
        x /= 100
    elif pct and x > 1:
        x /= 100  # 复购率写成 35 的按 35% 算
    return x


def _norm(s):
    s = str(s or "").strip().lower()
    s = re.sub(r"[（(][^）)]*[）)]", "", s)  # 去掉「（元/件）」
    return re.sub(r"[\s　]+", "", s)


def map_cols(head):
    idx = {}
    for j, v in enumerate(head):
        n = _norm(v)
        if n and n not in idx:
            idx[n] = j
    out = {}
    for k, al in ALIAS.items():
        for a in al:
            if a in idx:
                out[k] = idx[a]
                break
    for k, al in ALIAS.items():
        if k in out:
            continue
        for h, j in idx.items():
            if h in BLOCK_WORDS:
                continue
            if any(h.startswith(a) or h.endswith(a) for a in al):
                out[k] = j
                break
    return out


def load_records(f):
    """读第一个表，找到表头行。返回（记录列表, 认到的列, 缺的列）"""
    if f.suffix.lower() == ".csv":
        import csv
        rows = list(csv.reader(hk.read_text(f).splitlines()))
    else:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
        ws = wb.active
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
    if not rows:
        raise hk.UserError(f"{f.name} 是空表")

    head_i, mapping = None, {}
    for i in range(min(len(rows), 12)):
        m = map_cols(rows[i])
        if "品名" in m and ("售价" in m or "成本" in m):
            head_i, mapping = i, m
            break
    if head_i is None:
        raise hk.UserError(f"{f.name} 前 12 行里没找到表头：表头要有一行写着「品名」「售价」「成本」"
                           "（也可以叫 商品名 / 单价 / 采购成本）")

    for k in ("售价", "成本"):
        if k not in mapping:
            raise hk.UserError(f"表头里缺「{k}」这一列，没它算不了毛利；补上再跑")

    recs = []
    for i in range(head_i + 1, len(rows)):
        row = rows[i]
        rec = {k: (row[j] if j < len(row) else None) for k, j in mapping.items()}
        if not any(str(v or "").strip() for v in rec.values()):
            continue
        rec["_row"] = i + 1
        recs.append(rec)
    if not recs:
        raise hk.UserError(f"{f.name} 表头下面没有数据行")
    hints = [(k, DEFAULTS[k][0], DEFAULTS[k][1]) for k in DEFAULTS if k not in mapping]
    return recs, mapping, hints


# ---------- 打分 ----------

def s_need(c):
    sz, ms = c["搜索量"], c["月销"]
    if sz and sz > 0:
        if sz >= 50000:
            return 5, f"月搜索 {sz:,.0f}"
        if sz >= 10000:
            return 3, f"月搜索 {sz:,.0f}"
        return 1, f"月搜索只有 {sz:,.0f}"
    if ms and ms > 0:
        s = 5 if ms >= 1000 else 3 if ms >= 200 else 1
        return s, f"没填搜索量，按月销 {ms:,.0f} 估"
    return 2, "搜索量和月销都没填"


def s_race(c):
    n, h = c["在售数"], c["集中度"]
    if n is None and h is None:
        return 2, "在售数和头部集中度都没填"
    s, parts = 5, []
    if n is not None:
        s = min(s, 5 if n <= 200 else 3 if n <= 2000 else 1)
        parts.append(f"在售 {n:,.0f}")
    if h is not None:
        s = min(s, 5 if h <= 0.4 else 3 if h <= 0.6 else 1)
        parts.append(f"头部 {h:.0%}")
    return s, "、".join(parts)


def s_money(c):
    g, r = c["gross"], c["rate"]
    if g <= 0:
        return 1, f"毛利 {g:,.1f} 元，卖一单亏一单"
    if r >= 0.30 and g >= 30:
        return 5, f"毛利 {g:,.1f} 元 / {r:.0%}"
    if r >= 0.15 and g >= 10:
        return 3, f"毛利 {g:,.1f} 元 / {r:.0%}"
    return 1, f"毛利只有 {g:,.1f} 元 / {r:.0%}"


def s_repeat(c):
    cr = c["复购率"]
    if cr is None:
        return 2, "没填复购率"
    if cr >= 0.3:
        return 5, f"复购 {cr:.0%}"
    if cr >= 0.1:
        return 3, f"复购 {cr:.0%}"
    return 1, f"复购只有 {cr:.0%}"


def s_ship(c):
    w, fragile = c["重量"], c["易碎"]
    if w is None and not fragile:
        return 3, "没填重量"
    base = 5 if (w is None or w <= 0.5) else 3 if w <= 2 else 1
    why = "重量没填" if w is None else f"{w:g}kg"
    if fragile:
        base = max(1, base - 2)
        why += "、易碎"
    return base, why


LIC_HIGH = ("医疗器械", "二类", "三类", "3c", "ccc", "特殊", "危化", "危险", "药品", "处方",
            "烟草", "保健食品", "婴幼儿", "奶粉", "酒类", "成人用品", "金融", "计量器具")
LIC_MID = ("食品", "化妆品", "备案", "质检", "检测", "卫生", "许可", "经营许可", "普通", "认证")
LIC_NONE = ("无需", "不需", "不用", "没有", "无资质", "无要求", "无")


def s_legal(c):
    t = c["资质_n"]
    if not t:
        return 2, "没填资质要求，先查类目"
    if any(k in t for k in LIC_HIGH):
        return 1, "要特殊资质"
    if any(k in t for k in LIC_NONE):
        return 5, "不用资质"
    if any(k in t for k in LIC_MID):
        return 3, "要普通资质"
    return 5, "不用资质"


def s_supply(c):
    moq, terms = c["起订量"], c["账期"]
    moq = 300 if moq is None else moq
    terms = 0 if terms is None else terms
    why = f"起订 {moq:,.0f} 件、账期 {terms:g} 天" + ("（起订量按 300 估）" if c["起订量"] is None else "")
    if moq <= 100 and terms >= 15:
        return 5, why
    if moq <= 500 and terms >= 0:
        return 3, why
    return 1, why


def s_content(c):
    t = c["拍摄_n"]
    if not t:
        return 3, "没填拍摄难度"
    if any(k in t for k in ("难", "复杂", "演示", "模特", "体验", "看不见")):
        return 1, "不好拍"
    if any(k in t for k in ("易", "简单", "白底", "好拍", "容易")):
        return 5, "好拍"
    return 3, "一般"


SCORERS = {"需求": s_need, "竞争": s_race, "毛利": s_money, "复购": s_repeat,
           "物流": s_ship, "合规": s_legal, "供应": s_supply, "内容": s_content}


def weak_of(sc, why):
    bad = sorted([k for k in ORDER if sc[k] <= 3], key=lambda k: (sc[k], -dict((d["k"], d["w"]) for d in DIMS)[k]))
    return "；".join(f"{k} {sc[k]} 分（{why[k]}）" for k in bad[:2]) or "没有明显短板"


def decide(c, total, sc):
    dead = []
    if c["gross"] <= 0:
        dead.append(f"毛利为负（{c['gross']:,.1f} 元）")
    elif c["rate"] < 0.10:
        dead.append(f"毛利率只有 {c['rate']:.0%}，低于 10%")
    if sc["合规"] <= 1:
        dead.append("要特殊资质，短期办不下来")
    if sc["需求"] <= 1:
        dead.append("需求太小")
    if total < 55:
        dead.append(f"总分 {total:.0f}，低于淘汰线 55")
    if dead:
        return "淘汰", "；".join(dead)
    if total >= 75:
        return "优先做", VERDICT["优先做"]
    if total >= 65:
        return "小批量试", VERDICT["小批量试"]
    return "观察", VERDICT["观察"]


def build_rows(recs, fee, cost_rate):
    rows, skipped = [], []
    for rec in recs:
        name = str(rec.get("品名") or "").strip()
        if not name:
            skipped.append((rec["_row"], f"第 {rec['_row']} 行", "没写品名，分不清是哪个品"))
            continue
        price, cost = num(rec.get("售价")), num(rec.get("成本"))
        if price is None or price <= 0 or cost is None or cost < 0:
            skipped.append((rec["_row"], name, "售价或成本不是数字"))
            continue
        ship = num(rec.get("运费")) or 0.0
        gross = price - cost - ship - price * fee - price * cost_rate
        rate = gross / price
        c = {
            "price": price, "cost": cost, "ship": ship, "gross": gross, "rate": rate,
            "breakeven": (cost + ship) / (1 - fee - cost_rate),
            "搜索量": num(rec.get("搜索量")), "月销": num(rec.get("月销")),
            "在售数": num(rec.get("在售数")), "集中度": num(rec.get("头部集中度"), pct=True),
            "复购率": num(rec.get("复购率"), pct=True), "重量": num(rec.get("重量")),
            "起订量": num(rec.get("起订量")), "账期": num(rec.get("账期")),
            "资质_n": _norm(rec.get("资质")), "拍摄_n": _norm(rec.get("拍摄")),
        }
        yes = _norm(rec.get("易碎"))
        c["易碎"] = bool(yes) and not any(k in yes for k in ("否", "不", "no", "n"))
        sc, why = {}, {}
        for d in DIMS:
            sc[d["k"]], why[d["k"]] = SCORERS[d["k"]](c)
        total = round(sum(sc[d["k"]] * d["w"] for d in DIMS) / 5 * 100, 1)
        verdict, reason = decide(c, total, sc)
        rows.append({
            "name": name, "row": rec["_row"], "price": price, "cost": cost, "ship": ship,
            "月销": c["月销"], "搜索量": c["搜索量"], "在售数": c["在售数"], "集中度": c["集中度"],
            "gross": gross, "rate": rate, "breakeven": c["breakeven"],
            "sc": sc, "why": why, "total": total, "verdict": verdict, "reason": reason,
            "weak": weak_of(sc, why),
        })
    rows.sort(key=lambda r: (-r["total"], -r["gross"], r["name"]))
    for i, r in enumerate(rows, 1):
        r["rank"] = i
    return rows, skipped


# ---------- Excel ----------

HEAD = ["排名", "品名", "售价", "成本", "运费", "月销", "搜索量", "在售数", "头部集中度",
        "毛利额", "毛利率", "保本价", "需求", "竞争", "毛利", "复购", "物流", "合规", "供应", "内容",
        "总分", "结论", "理由", "主要短板"]
WIDTH = [5, 24, 8, 8, 7, 9, 10, 9, 11, 10, 9, 10, 6, 6, 6, 6, 6, 6, 6, 6, 8, 10, 34, 40]
FILL = {"优先做": "C6EFCE", "小批量试": "DDEBF7", "观察": "FFF2CC", "淘汰": "F8CBAD"}


def write_xlsx(out, platform, fee, cost_rate, rows, skipped, hints):
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "评分"
    ws.append([f"选品评分：{len(rows)} 个候选品，平台 {platform}（扣点 {fee:.1%}），成本率 {cost_rate:.0%}；"
               "总分满分 100，55 分以下淘汰；毛利额 = 售价 − 成本 − 运费 − 平台扣点 − 成本率 × 售价，"
               "保本价 =（成本 + 运费）÷（1 − 扣点 − 成本率）"])
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(HEAD))
    ws["A1"].font = Font(bold=True, size=11)
    ws["A1"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[1].height = 44
    ws.append(HEAD)
    thin = Side(style="thin", color="999999")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)
    for c in ws[2]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for r in rows:
        ws.append([r["rank"], r["name"], r["price"], r["cost"], r["ship"],
                   r["月销"], r["搜索量"], r["在售数"], r["集中度"],
                   round(r["gross"], 2), round(r["rate"], 4), round(r["breakeven"], 2)] +
                  [r["sc"][k] for k in ORDER] +
                  [r["total"], r["verdict"], r["reason"], r["weak"]])
        xr = ws.max_row
        for col in range(1, len(HEAD) + 1):
            c = ws.cell(xr, col)
            c.border = bd
            c.alignment = Alignment(vertical="center", wrap_text=col in (2, 23, 24),
                                    horizontal="left" if col in (2, 23, 24) else "center")
        for col in (3, 4, 5, 10, 12):
            ws.cell(xr, col).number_format = "#,##0.00"
        ws.cell(xr, 11).number_format = "0.0%"
        ws.cell(xr, 9).number_format = "0%"
        for col in (6, 7, 8):
            ws.cell(xr, col).number_format = "#,##0"
        vc = ws.cell(xr, 22)
        vc.font = Font(bold=True)
        vc.fill = PatternFill("solid", fgColor=FILL.get(r["verdict"], "FFFFFF"))
        ws.cell(xr, 21).font = Font(bold=True)
    for i, w in enumerate(WIDTH, 1):
        ws.column_dimensions[ws.cell(2, i).column_letter].width = w
    ws.freeze_panes = "C3"

    s2 = wb.create_sheet("评分标准")
    s2.append(["维度", "权重", "看表里哪几列", "1 分", "3 分", "5 分"])
    for c in s2[1]:
        c.font, c.fill = Font(bold=True), PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for d in DIMS:
        s2.append([d["k"], d["w"], d["src"], d["s1"], d["s3"], d["s5"]])
    s2.append(["合计", sum(d["w"] for d in DIMS), "总分 = Σ（每维得分 × 权重）÷ 5 × 100，满分 100",
               "", "", ""])
    s2.cell(s2.max_row, 1).font = Font(bold=True)
    for row in s2.iter_rows(min_row=2, max_row=s2.max_row):
        for c in row:
            c.alignment = Alignment(vertical="top", wrap_text=True)
        row[1].number_format = "0%"
    for col, w in zip("ABCDEF", [10, 8, 34, 46, 46, 46]):
        s2.column_dimensions[col].width = w

    s3 = wb.create_sheet("怎么填")
    lines = [
        "「评分」页是算出来的，别直接改分数；要改就把「售价」「成本」「运费」「月销」这些原始数改掉，重跑 score。",
        "成本率是什么：售价里除采购成本之外的开销——退货、包装、人工、推广、售后，默认 35%。做跨境、退货高、要投流的往上调（40%–50%），纯铺货的往下调。",
        "平台扣点：淘宝按 1%、天猫 4%、拼多多 0.6%、抖音 5%、京东 5%、1688 2%；实际按你的类目和店铺类型算，跑的时候用 --fee 改。",
        "保本价：卖到这个价才不亏（成本 + 运费 刚好被扣点和成本率吃掉）。实际定价要在保本价上留出 30% 以上的毛利。",
        "总分的淘汰线是 55 分；另外毛利为负、毛利率低于 10%、要特殊资质、需求太小，只要中一条就直接淘汰。",
        "「优先做」= 75 分以上；「小批量试」= 65–75 分；「观察」= 55–65 分。分数是拿表里的数算的，数不准结论就不准。",
        "月销写成「1.2万」这种文字也能读，但最好改成纯数字；百分比写 0.35 或者 35% 都认。",
    ]
    for x in lines:
        s3.append([x])
    s3.append([])
    s3.append(["表里缺的列（打分时用了默认值）"])
    s3.cell(s3.max_row, 1).font = Font(bold=True)
    for k, dflt, how in hints:
        s3.append([f"缺「{k}」，{dflt}。怎么补：{how}"])
    if skipped:
        s3.append([])
        s3.append(["没参与打分的行（售价或成本不是数字）"])
        s3.cell(s3.max_row, 1).font = Font(bold=True)
        for rn, nm, why in skipped:
            s3.append([f"第 {rn} 行「{nm}」：{why}"])
    s3.column_dimensions["A"].width = 120
    for row in s3.iter_rows(min_row=1, max_row=s3.max_row):
        row[0].alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(str(out))


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        s = self.d.sections[0]
        s.page_width, s.page_height = Cm(21), Cm(29.7)
        s.top_margin = s.bottom_margin = Cm(2.0)
        s.left_margin = s.right_margin = Cm(2.2)

    def run(self, p, text, size=11, font="宋体", bold=False, color=None):
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor
        r = p.add_run(text)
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
        q.paragraph_format.line_spacing = 1.35
        q.paragraph_format.space_before, q.paragraph_format.space_after = Pt(before), Pt(after)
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

    def table(self, head, rows, widths, size=9):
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
                self.run(c.paragraphs[0], "" if v is None else str(v), size, "黑体" if hd else "宋体", hd)
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p()
        return t

    def save(self, out):
        self.d.save(str(out))


def yuan(v):
    return f"{v:,.2f}"


def pct(v):
    return "—" if v is None else f"{v * 100:.1f}%"


def doc_from_rows(out, platform, fee, cost_rate, rows, source):
    d = Doc()
    d.p("电商选品评分结论", 20, "黑体", True, center=True, after=2)
    d.hint(f"{len(rows)} 个候选品　平台 {platform}（扣点 {fee:.1%}）　成本率 {cost_rate:.0%}　"
           f"详细数字见 {source}")
    top = [r for r in rows if r["verdict"] == "优先做"]
    try_it = [r for r in rows if r["verdict"] == "小批量试"]
    watch = [r for r in rows if r["verdict"] == "观察"]
    dead = [r for r in rows if r["verdict"] == "淘汰"]
    avg = sum(r["total"] for r in rows) / len(rows) if rows else 0

    d.h("一、一句话结论")
    d.p(f"{len(rows)} 个候选品平均 {avg:.0f} 分：优先做 {len(top)} 个，小批量试 {len(try_it)} 个，"
        f"观察 {len(watch)} 个，淘汰 {len(dead)} 个。")
    if top:
        d.p("先动这几个：" + "、".join(r["name"] for r in top[:3]) +
            "。毛利撑得住、竞争还没堵死，值得先花钱打样。", after=4)
    else:
        d.p("没有 75 分以上的品：要么都还不够好，要么表里的数据不全。先把「搜索量、在售数、复购率、"
            "资质」补齐再重算一遍，别拿一份缺数据的表硬做决定。", after=4)
    if dead:
        d.p("直接淘汰：" + "、".join(r["name"] for r in dead) + "。原因见第三节，多数是毛利撑不住或者要资质。",
            after=4)

    d.h("二、前 5 名")
    five = rows[:5]
    d.table(["排名", "品名", "总分", "毛利额", "毛利率", "保本价", "结论"],
            [[r["rank"], r["name"], f"{r['total']:.1f}", yuan(r["gross"]), pct(r["rate"]),
              yuan(r["breakeven"]), r["verdict"]] for r in five],
            [1.2, 4.6, 1.5, 2.0, 1.7, 2.0, 1.9])
    for r in five:
        strong = [k for k in ORDER if r["sc"][k] >= 5][:3]
        d.p(f"{r['rank']}. {r['name']}（{r['total']:.1f} 分，{r['verdict']}）", 11, "黑体", True, before=6, after=2)
        d.p(f"　分数：需求 {r['sc']['需求']}、竞争 {r['sc']['竞争']}、毛利 {r['sc']['毛利']}、复购 "
            f"{r['sc']['复购']}、物流 {r['sc']['物流']}、合规 {r['sc']['合规']}、供应 {r['sc']['供应']}、"
            f"内容 {r['sc']['内容']}。" + (f"拿满 5 分的是{'、'.join(strong)}。" if strong else ""), 10)
        d.p(f"　钱：售价 {yuan(r['price'])}、成本 {yuan(r['cost'])}、运费 {yuan(r['ship'])}，"
            f"一件毛利 {yuan(r['gross'])}（{pct(r['rate'])}）；卖到 {yuan(r['breakeven'])} 才保本，"
            f"低于这个价就是白干。", 10)
        d.p(f"　先验：{NEXT[min(ORDER, key=lambda k: r['sc'][k])]}。", 10)

    d.h("三、淘汰的及原因")
    if dead:
        d.table(["品名", "总分", "毛利率", "淘汰原因"],
                [[r["name"], f"{r['total']:.1f}", pct(r["rate"]), r["reason"]] for r in dead],
                [4.2, 1.3, 1.6, 8.0])
        d.hint("淘汰是「现在这批数据下不划算」，不是这个品永远不能做：成本降下来、或者换个规格换个小类目，"
               "重新填数再跑一次就行。")
    else:
        d.p("这批没有触发淘汰线的。")
    if watch:
        d.p("观察名单：" + "、".join(f"{r['name']}（{r['total']:.0f} 分，{r['reason']}）" for r in watch) + "。", 10)

    d.h("四、下一步验证动作")
    for i, x in enumerate([
        "核成本：前 5 名每个再找 2 家供应商报价，问清含税还是不含税、含不含包装、首批起订量、补货周期。",
        "核运费：按带包装的实际重量和体积问快递/货代，易碎的加泡沫和破损率（按 3%–5% 算）。",
        "买样：前 5 名各买 1 件，自己拍 3 张白底图，看卖点能不能一眼说清；拍不出来的直接降级。",
        "查资质：逐个查类目要不要备案、3C、医疗器械许可、食品经营许可，办不下来的直接放弃，别等上架才被下架。",
        "算退货：问供应商或者看竞品评价里的退货原因，退货率高的把成本率往上调 10 个点重算。",
        "小步备货：首批不超过 4 周能卖完的量；跑通点击率（主图点击低于 3% 就换图）再加单。",
    ], 1):
        d.p(f"{i}. {x}", 10, after=2)

    d.h("五、说明")
    d.p("这份结论是本机按表里的数和固定规则算出来的：不联网、不查价、不调模型，分数只反映你填的数据。"
        "平台扣点、成本率都可以改，改完重跑，结论会跟着变。谈供应商、看实际退货、查资质这些事本技能做不了，"
        "但列在第四节的验证动作里。", 9, color=(90, 90, 90))
    d.save(out)


# ---------- 读评分表 ----------

def read_score(f):
    from openpyxl import load_workbook
    wb = load_workbook(str(f), data_only=True)
    ws = wb["评分"] if "评分" in wb.sheetnames else wb.active
    hr = None
    for r in range(1, min(ws.max_row, 10) + 1):
        vals = [str(ws.cell(r, j).value or "").strip() for j in range(1, ws.max_column + 1)]
        if "品名" in vals and "总分" in vals:
            hr = r
            break
    if not hr:
        raise hk.UserError(f"{f.name} 里没找到「品名」「总分」表头，用 score 出的评分表")
    col = {str(ws.cell(hr, j).value or "").strip(): j for j in range(1, ws.max_column + 1)}
    rows = []
    for r in range(hr + 1, ws.max_row + 1):
        name = str(ws.cell(r, col["品名"]).value or "").strip()
        if not name:
            continue
        g = lambda k: ws.cell(r, col[k]).value if k in col else None  # noqa: E731
        rows.append({
            "rank": int(g("排名") or len(rows) + 1), "name": name,
            "price": float(g("售价") or 0), "cost": float(g("成本") or 0),
            "ship": float(g("运费") or 0), "gross": float(g("毛利额") or 0),
            "rate": float(g("毛利率") or 0), "breakeven": float(g("保本价") or 0),
            "sc": {k: int(g(k) or 0) for k in ORDER},
            "total": float(g("总分") or 0),
            "verdict": str(g("结论") or "").strip() or "观察",
            "reason": str(g("理由") or "").strip(),
            "weak": str(g("主要短板") or "").strip(),
        })
    if not rows:
        raise hk.UserError(f"{f.name} 的「评分」页里没有数据行")
    rows.sort(key=lambda r: r["rank"])
    return rows


# ---------- 命令 ----------

def cmd_factors(a):
    print("电商选品 8 个评分维度（权重加起来 100%）：\n")
    for d in DIMS:
        print(f"【{d['k']}】权重 {d['w']:.0%}　看表里的：{d['src']}")
        print(f"  5 分｜{d['s5']}")
        print(f"  3 分｜{d['s3']}")
        print(f"  1 分｜{d['s1']}")
        print()
    print("总分 = Σ（每维得分 × 权重）÷ 5 × 100，满分 100。")
    print("优先做 75 分以上；小批量试 65–75；观察 55–65；55 以下淘汰。")
    print("另外四条硬门槛，中一条直接淘汰：毛利为负、毛利率低于 10%、要特殊资质、需求只有 1 分。")
    print("\n这个技能只看表里的数：数不准，分数就不准。缺列时按默认值算，score 会逐条提示。")
    return 0


def fee_of(a):
    plat = (a.platform or "淘宝").strip()
    if a.fee is not None:
        fee = a.fee / 100 if a.fee > 1 else a.fee
        plat = plat or "自定义"
    elif plat in PLATFORM:
        fee = PLATFORM[plat]
    else:
        hit = next((k for k in PLATFORM if k in plat or plat in k), None)
        if not hit:
            raise hk.UserError(f"平台写：{'、'.join(PLATFORM)}；或者用 --fee 0.05 直接写扣点")
        plat, fee = hit, PLATFORM[hit]
    if not 0 <= fee < 1:
        raise hk.UserError("平台扣点要在 0 和 1 之间，比如 0.05 表示 5%")
    return plat, fee


def rate_of(a):
    r = a.cost_rate
    if r > 1:
        if r <= 100:
            print(f"（成本率写成 {r:.0f}，按 {r:.0f}% 算；下次写 0.{int(r)} 更好）")
            r /= 100
        else:
            raise hk.UserError("成本率写小数：0.35 表示 35%")
    if not 0 <= r < 1:
        raise hk.UserError("成本率要在 0 和 1 之间，比如 0.35")
    return r


def cmd_score(a):
    f = hk.need_file(a.file, ".xlsx", ".csv")
    plat, fee = fee_of(a)
    cost_rate = rate_of(a)
    if fee + cost_rate >= 1:
        raise hk.UserError(f"平台扣点 {fee:.1%} + 成本率 {cost_rate:.0%} 已经 ≥ 100%，保本价算不出来；调低成本率")
    recs, mapping, hints = load_records(f)
    rows, skipped = build_rows(recs, fee, cost_rate)
    if not rows:
        raise hk.UserError("没有一行能算：售价和成本都要是数字。先跑 check 看哪些行缺数")

    print(f"读到 {len(recs)} 行，算出 {len(rows)} 个；平台 {plat}（扣点 {fee:.1%}），成本率 {cost_rate:.0%}\n")
    if hints:
        print("缺的列（按默认值算）：")
        for k, dflt, how in hints:
            print(f"  ⚠ 缺「{k}」，{dflt} —— {how}")
        print()
    if skipped:
        print("没参与打分的行：")
        for rn, nm, why in skipped:
            tag = f"「{nm}」" if nm != f"第 {rn} 行" else ""
            print(f"  ✘ 第 {rn} 行{tag}：{why}，补上再跑")
        print()

    print(f"{cell('排名', 6)}{cell('品名', 26)}{'总分':>6}{'毛利':>10}{'毛利率':>9}{'保本价':>10}  结论")
    for r in rows[:15]:
        print(f"{cell(r['rank'], 6)}{cell(r['name'], 26)}{r['total']:>6.1f}{r['gross']:>10,.2f}"
              f"{r['rate']:>9.1%}{r['breakeven']:>10,.2f}  {r['verdict']}")
    if len(rows) > 15:
        print(f"… 还有 {len(rows) - 15} 个，见 Excel")
    cnt = {}
    for r in rows:
        cnt[r["verdict"]] = cnt.get(r["verdict"], 0) + 1
    print("\n" + "、".join(f"{k} {v} 个" for k, v in cnt.items()))
    dead = [r for r in rows if r["verdict"] == "淘汰"]
    if dead:
        print("\n淘汰的，以及为什么：")
        for r in dead:
            print(f"  {r['rank']}. {r['name']}：{r['reason']}")

    xlsx = out_path(a.out, "选品评分.xlsx")
    write_xlsx(xlsx, plat, fee, cost_rate, rows, skipped, hints)
    doc = out_path(a.doc, "选品结论.docx")
    doc_from_rows(doc, plat, fee, cost_rate, rows, xlsx.name)
    print(f"\n已存：{xlsx}")
    print(f"已存：{doc}")
    print("分数是拿你表里的数算的：成本、运费、扣点一变，排名就会变；谈完供应商重跑一次。")
    return 0


def cmd_report(a):
    from openpyxl import load_workbook
    f = hk.need_file(a.file, ".xlsx")
    rows = read_score(f)
    wb0 = load_workbook(str(f), data_only=True)
    ws = wb0["评分"] if "评分" in wb0.sheetnames else wb0.active
    plat = "淘宝"
    title = str(ws.cell(1, 1).value or "")
    fee, cost_rate = 0.01, 0.35
    m = re.search(r"扣点 ([\d.]+)%", title)
    if m:
        fee = float(m[1]) / 100
    m = re.search(r"成本率 (\d+)%", title)
    if m:
        cost_rate = float(m[1]) / 100
    m = re.search(r"平台 (\S+?)（", title)
    if m:
        plat = m[1]
    out = out_path(a.out, "选品结论.docx")
    doc_from_rows(out, plat, fee, cost_rate, rows, f.name)
    print(f"读了 {len(rows)} 个候选品（{f.name}）")
    for r in rows[:5]:
        print(f"  {r['rank']}. {r['name']}　{r['total']:.1f} 分　{r['verdict']}")
    print(f"\n已存：{out}\n只出结论 Word，评分表还是原来那份；要重算分数改原始表再跑 score。")
    return 0


def cmd_check(a):
    f = hk.need_file(a.file, ".xlsx", ".csv")
    plat, fee = fee_of(a)
    cost_rate = rate_of(a)
    recs, mapping, hints = load_records(f)
    print(f"读到 {len(recs)} 行候选品，表头认出 {len(mapping)} 列：{'、'.join(mapping)}")
    print(f"按平台 {plat}（扣点 {fee:.1%}）、成本率 {cost_rate:.0%} 检查\n")

    bad = 0
    print("一、缺的列")
    if hints:
        for k, dflt, how in hints:
            print(f"  ⚠ 缺「{k}」：{dflt}。怎么补：{how}")
    else:
        print("  ✔ 没缺列（品名、售价、成本必填；其余列能补就补，补了分数才准）")
    print()

    print("二、逐行检查")
    seen, ms_all = {}, []
    for rec in recs:
        ms_all.append(num(rec.get("月销")) or 0)
    med = sorted(ms_all)[len(ms_all) // 2] if ms_all else 0
    for rec in recs:
        rn = rec["_row"]
        raw_name = str(rec.get("品名") or "").strip()
        name = raw_name or f"第 {rn} 行"
        price, cost = num(rec.get("售价")), num(rec.get("成本"))
        ship = num(rec.get("运费")) or 0.0
        ms, sz = num(rec.get("月销")), num(rec.get("搜索量"))
        n = num(rec.get("在售数"))
        issues = []

        if not raw_name:
            issues.append(("✘", "没写品名：这一行分不清是哪个品。补上品名，或者整行删掉"))
        if price is None or price <= 0:
            issues.append(("✘", "售价不是数字或者 ≤ 0：填到手价（含运费的那档），别填划线价"))
        if cost is None or cost < 0:
            issues.append(("✘", "成本没填：填含税采购价，不含运费；拿不到就按报价最高那家填"))
        if price and cost is not None and cost >= price:
            issues.append(("✘", f"成本 {cost:g} ≥ 售价 {price:g}：卖一件亏一件，先核是不是填了整箱价或者没除数量"))
        if price and cost is not None and price > 0:
            gross = price - cost - ship - price * fee - price * cost_rate
            rate = gross / price
            be = (cost + ship) / (1 - fee - cost_rate)
            if gross <= 0:
                issues.append(("✘", f"算下来毛利 {gross:.2f} 元：保本价 {be:.2f}，现在卖 {price:g}。"
                                     "要么压成本，要么提价，要么不做"))
            elif rate < 0.10:
                issues.append(("⚠", f"毛利率只有 {rate:.1%}（毛利 {gross:.2f} 元，保本价 {be:.2f}）："
                                     "低于 10%，推广费一花就亏"))
            elif rate < 0.15:
                issues.append(("⚠", f"毛利率 {rate:.1%}，偏薄：留不出降价和投流的空间"))
        if ms is None:
            issues.append(("⚠", "月销没填或读不出数：补近 30 天销量，需求分只能看搜索量"))
        elif ms < 0:
            issues.append(("⚠", f"月销是负数（{ms:g}）：肯定填错了，补近 30 天真实销量"))
        elif ms == 0:
            issues.append(("⚠", "月销写 0：是真的没卖，还是没抓到？看 7 天和 30 天的数对一遍"))
        if sz is not None and ms is not None and sz > 0 and ms > sz * 3:
            issues.append(("⚠", f"月销 {ms:,.0f} 是搜索量 {sz:,.0f} 的 {ms / sz:.1f} 倍：不正常，"
                                 "多半是把类目总销量当成这个品的，或者含刷单/预售，回去对一下数据源"))
        if ms and med and ms > med * 10:
            issues.append(("⚠", f"月销 {ms:,.0f} 是这批中位数 {med:,.0f} 的 {ms / med:.0f} 倍："
                                 "先确认单位（件 / 单 / 箱）和统计口径，别让它把排名带偏"))
        if (sz is None or sz <= 0) and ms and ms >= 200:
            issues.append(("⚠", "没有搜索量但有月销：补搜索量，不然判断不了还有多少人没买"))
        if n is None or n <= 0:
            issues.append(("⚠", "在售数没填：搜同类词看「共 N 件商品」，竞争分现在按 2 分算"))
        h = num(rec.get("头部集中度"))
        if h is not None and h > 1:
            issues.append(("⚠", f"头部集中度写成 {h:g}：写 0.55 或者 55%，别写 55"))
        lic = _norm(rec.get("资质"))
        if any(k in lic for k in LIC_HIGH):
            issues.append(("✘", f"资质写的是「{rec.get('资质')}」：要特殊资质，没证上架会被下架、罚款。"
                                 "先问供应商有没有证、证在谁名下、有效期到什么时候；没有就换品"))
        elif not lic:
            issues.append(("⚠", "资质要求没填：先查类目要不要备案、3C、检测报告，合规 1 分的品直接淘汰"))
        if name in seen:
            issues.append(("⚠", f"和第 {seen[name]} 行重名：一个品一行，规格不同就写在品名里（500ml / 1L）"))
        else:
            seen[name] = rn
        raw_ms = rec.get("月销")
        if isinstance(raw_ms, str) and ms is not None:
            t = re.sub(r"[,，\s]", "", raw_ms)
            if not re.fullmatch(r"-?\d+(?:\.\d+)?", t):
                issues.append(("⚠", f"月销是文字「{raw_ms}」：按 {ms:,.0f} 读了，"
                                     "建议在表里改成纯数字，免得下次读错"))

        if issues:
            print(f"\n· 第 {rn} 行" + (f"「{raw_name}」" if raw_name else "（没写品名）"))
            for lv, msg in issues:
                if lv == "✘":
                    bad += 1
                print(f"  {lv} {msg}")
    if not bad:
        print("\n（上面没有 ✘；⚠ 是有风险的地方，按提示补数就行）")

    print("\n三、结论")
    print(f"  ✘ {bad} 条必须改，改完再跑 score；⚠ 的补上了分数才准。")
    print("  缺的列优先补：搜索量、在售数、头部集中度、资质——这四项直接决定需求、竞争、合规三个维度。")
    print("  补好后：score 候选品.xlsx --platform " + plat + " --cost-rate " + f"{cost_rate:g}")
    return 0


SAMPLE = [
    ["品名", "售价", "成本", "运费", "月销", "搜索量", "在售数", "头部集中度", "复购率",
     "重量kg", "易碎", "资质要求", "起订量", "账期天", "拍摄难度"],
    ["折叠猫抓板 加大号", 39.9, 11, 4.5, 3200, 68000, 1200, 0.35, 0.25, 0.35, "否", "无", 200, 15, "易"],
    ["便携宠物饮水杯", 49, 16, 5, 1800, 42000, 900, 0.30, 0.18, 0.25, "否", "无", 200, 15, "易"],
    ["桌面亚克力收纳盒", 29.9, 9.5, 4, 5400, 91000, 3200, 0.55, 0.08, 0.5, "是", "无", 500, 0, "易"],
    ["真丝眼罩 桑蚕丝", 69, 22, 4, 900, 26000, 600, 0.45, 0.12, 0.1, "否", "无", 100, 30, "中"],
    ["陶瓷马克杯 400ml", 45, 12, 8, 2100, 55000, 2800, 0.60, 0.10, 0.6, "是", "无", 500, 0, "中"],
    ["儿童电动牙刷 3-12 岁", 129, 58, 6, 700, 33000, 400, 0.50, 0.35, 0.3, "否", "3C 认证", 300, 30, "中"],
    ["露营折叠桌 铝合金", 199, 96, 22, 260, 14000, 800, 0.50, 0.05, 4.2, "否", "无", 100, 15, "难"],
    ["蒸汽眼罩 30 片装", 59, 18, 5, 1500, 47000, 1500, 0.40, 0.40, 0.2, "否", "普通（质检报告）", 500, 0, "易"],
    ["磁吸手机支架", 25, 6, 3.5, 8200, 120000, 6500, 0.70, 0.06, 0.12, "否", "无", 1000, 0, "易"],
    ["颈椎按摩仪 充电款", 299, 168, 12, 320, 38000, 500, 0.55, 0.18, 0.9, "否", "医疗器械（二类）", 200, 15, "难"],
    ["香薰蜡烛 大豆蜡 200g", 89, 19, 6, 1100, None, 1100, 0.35, 0.22, 0.4, "是", "无", 300, 15, "中"],
    ["折叠雨伞 防晒款", 45, 15, 6, "1.4万", 24000, 2100, 0.50, 0.04, 0.38, "否", "无", 500, 0, "易"],
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    out = out_path(a.out, "选品示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "候选品"
    for row in SAMPLE:
        ws.append(row)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, w in enumerate([26, 8, 8, 7, 9, 10, 9, 11, 8, 9, 7, 20, 8, 8, 10], 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w
    for r in range(2, ws.max_row + 1):
        for col in (8, 9):
            ws.cell(r, col).number_format = "0%"
        for col in (2, 3, 4):
            ws.cell(r, col).number_format = "#,##0.00"
    ws.freeze_panes = "B2"
    ws2 = wb.create_sheet("怎么填")
    for x in [
        "这 12 个是示例，故意留了几个坑：香薰蜡烛没填搜索量、雨伞的月销写成了「1.4万」、"
        "折叠桌和按摩仪的毛利撑不住。跑 check 能看出来。",
        "必填：品名、售价（到手价）、成本（含税采购价，不含运费）。",
        "选填但影响打分：运费、月销、搜索量、在售数、头部集中度、复购率、重量kg、易碎、"
        "资质要求、起订量、账期天、拍摄难度。缺的列会用默认值，score 会提示。",
        "头部集中度填 0–1 的小数（0.35 = 35%），复购率一样；写成 35 也认，但容易被自己看错。",
        "一个品一行；规格不同就在品名里写清楚（400ml / 1L）。",
    ]:
        ws2.append([x])
    ws2.column_dimensions["A"].width = 110
    for row in ws2.iter_rows(min_row=1, max_row=ws2.max_row):
        row[0].alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(str(out))
    print(f"已存：{out}（12 个候选品，表里有一个「怎么填」页）")
    print("接着跑：")
    print("  xp.py check 选品示例.xlsx")
    print("  xp.py score 选品示例.xlsx --platform 淘宝")
    return 0


def doctor():
    import platform as pf
    ok = True
    print(f"Python {sys.version.split()[0]}（{pf.system()}）")
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：读表、写评分表没问题")
    except ImportError:
        ok = False
        print("openpyxl 没装：pip install openpyxl")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '已装')}：写结论 Word 没问题")
    except ImportError:
        ok = False
        print("python-docx 没装：pip install python-docx")
    print("这个技能在本机跑：不联网、不查价、不调模型，表里的数自己填。")
    print("结论：可以用。" if ok else "结论：先装上上面缺的库。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="xp.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    s.add_parser("factors", help="8 个评分维度和权重、每维的 1/3/5 分标准")
    c = s.add_parser("score", help="打分排名，出选品评分 Excel 和结论 Word")
    c.add_argument("file")
    c.add_argument("--cost-rate", type=float, default=0.35, help="成本率，默认 0.35")
    c.add_argument("--platform", default="淘宝", help="淘宝 / 天猫 / 拼多多 / 抖音 / 京东 / 1688")
    c.add_argument("--fee", type=float, help="平台扣点，直接写 0.05 表示 5%，不写按平台")
    c.add_argument("--out", help="评分表存哪，默认 选品评分.xlsx")
    c.add_argument("--doc", help="结论存哪，默认 选品结论.docx")
    c = s.add_parser("report", help="只出结论 Word（读 score 出的评分表）")
    c.add_argument("file")
    c.add_argument("--out")
    c = s.add_parser("check", help="检查候选品表：缺列、成本高于售价、毛利为负、销量异常")
    c.add_argument("file")
    c.add_argument("--cost-rate", type=float, default=0.35)
    c.add_argument("--platform", default="淘宝")
    c.add_argument("--fee", type=float)
    c = s.add_parser("sample", help="造 12 个候选品的示例表")
    c.add_argument("--out")
    return hk.run(p, {"factors": cmd_factors, "score": cmd_score, "report": cmd_report,
                      "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
