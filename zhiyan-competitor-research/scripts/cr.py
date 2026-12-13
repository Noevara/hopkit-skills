"""竞品调研：读一张竞品信息表（.xlsx / .csv），自动认出竞品名、价格档、核心功能、目标客户、渠道、
月活/销量、口碑评分、优点、缺点，做三件事：①「功能 × 竞品」有无矩阵，算功能覆盖率、独有功能、
缺失功能；②价格 × 功能覆盖率四象限定位；③相对我方的差距分析（谁领先、差哪些功能、哪些能低成本
补齐、哪些不必跟），再从功能空白、价格带空白、人群空白里找机会点，出《竞品对比.xlsx》和
《竞品调研报告.docx》。全部本机算，不联网、不抓数据、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import statistics
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

MAX_ROWS = 5000

# 表头别名：自动认列用，越具体的写在前面
ALIAS = {
    "name": ("竞品名称", "竞品名", "产品名称", "产品名", "品牌名称", "公司名称", "竞品", "产品", "品牌", "名称"),
    "price": ("价格档", "价格", "定价", "售价", "报价", "价位", "单价", "套餐价格", "月费", "年费"),
    "features": ("核心功能", "主要功能", "功能清单", "功能点", "核心卖点", "主要卖点", "特色功能", "功能", "卖点", "能力"),
    "customer": ("目标客户", "目标人群", "目标客群", "客户群体", "客户群", "面向客户", "适用人群", "客群", "人群", "客户定位"),
    "channel": ("销售渠道", "获客渠道", "推广渠道", "销售方式", "获客方式", "渠道"),
    "volume": ("月活/销量", "销量/用户数", "用户数/销量", "活跃用户数", "注册用户数", "月活跃用户", "月活", "MAU", "DAU",
               "用户数", "用户量", "销量", "销售额", "客户数", "装机量"),
    "score": ("口碑评分", "综合评分", "评分/口碑", "用户评分", "评分", "口碑", "打分", "星级"),
    "pros": ("优点", "优势", "亮点", "强项", "长处"),
    "cons": ("缺点", "劣势", "不足", "短板", "问题", "弱项"),
    "note": ("备注", "说明", "补充", "其他"),
    "mine": ("是否我方", "我方", "角色"),
}

SEP = re.compile(r"[;；、,，/|｜\n]+")
MINE_BRACKET = re.compile(r"[（(【\[]\s*我方\s*[）)】\]]")

# 缺点里找共识短板时额外看的词（功能名之外）
EXTRA = ("移动端", "报表", "自动化", "开放接口", "售后", "实施", "权限", "私有化", "客服",
         "审批", "集成", "数据看板", "安全", "合规", "多语言", "出海")
# 太泛、放进「功能空白」没有意义的词
SKIP_KW = {"价格", "便宜", "贵", "性价比", "好用", "易用", "稳定", "功能"}

HEAD_HELP = {
    "name": "竞品名（竞品名 / 竞品 / 产品名 / 产品名称 / 品牌 / 名称）",
    "features": "核心功能（核心功能 / 功能 / 卖点 / 功能点）",
    "price": "价格（价格档 / 价格 / 定价 / 售价 / 报价）",
}


# ---------- 小工具 ----------

def nz(s):
    return unicodedata.normalize("NFKC", str(s or "")).strip().lower()


def feat_norm(s):
    t = unicodedata.normalize("NFKC", str(s or "")).strip().lower()
    t = re.sub(r"\s+", "", t)
    return t.strip("。.·-—_/")


def cell_str(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def money(v):
    try:
        return f"{float(v):,.0f}"
    except (TypeError, ValueError):
        return str(v)


def pct(x, nd=1):
    return f"{float(x) * 100:,.{nd}f}%"


def compact(v):
    if v is None:
        return "—"
    if v >= 1e8:
        return f"{v / 1e8:.1f} 亿"
    if v >= 1e4:
        return f"{v / 1e4:.1f} 万"
    return f"{v:,.0f}"


def verdict_of(mine, best, lower):
    if mine is None or best is None:
        return "—"
    tol = max(1e-9, abs(best) * 0.002)
    if abs(mine - best) <= tol:
        return "持平"
    better = (mine < best) if lower else (mine > best)
    return "领先" if better else "落后"


# ---------- 读表 ----------

def norm_head(s):
    return re.sub(r"[\s：:]+", "", str(s or "").replace("　", " ").strip()).lower()


def head_bare(s):
    """去掉括号里的单位说明：「价格档（元/年）」→「价格档」。"""
    return re.sub(r"[（(][^）)]*[）)]", "", norm_head(s)).lower()


def head_match(cell, names):
    c = head_bare(cell)
    if not c:
        return 0
    for rank, n in enumerate(names):
        if c == head_bare(n):
            return 100 - rank
    for rank, n in enumerate(names):
        n = head_bare(n)
        if len(n) >= 2 and (c.startswith(n) or c.endswith(n)):
            return 60 - rank
    for rank, n in enumerate(names):
        n = head_bare(n)
        if len(n) >= 2 and n in c:
            return 40 - rank
    return 0


def find_header(rows):
    best = (0, -1, {})
    for i, row in enumerate(rows[:12]):
        total = 0
        cols = {}
        for j, c in enumerate(row):
            bk, bsc = None, 0
            for key, names in ALIAS.items():
                sc = head_match(c, names)
                if sc > bsc:
                    bk, bsc = key, sc
            if bk and bsc > 0:
                total += bsc
                if bk not in cols or bsc > cols[bk][0]:
                    cols[bk] = (bsc, j)
        if total > best[0] or (total == best[0] and len(cols) > len(best[2])):
            best = (total, i, cols)
    total, hi, cols = best
    if hi < 0 or total < 100 or ("name" not in cols and "features" not in cols):
        raise hk.UserError("没认出表头：至少要有一行写着「竞品名」和「核心功能」这样的列名，"
                           "前 12 行里都行。改好列名再跑，或者先跑 sample 看示例表的样子。")
    return hi, {k: v[1] for k, v in cols.items()}


def read_table(f):
    path = hk.need_file(f, ".xlsx", ".csv")
    rows = []
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        wb = load_workbook(str(path), read_only=True, data_only=True)
        try:
            ws = wb.active
            for row in ws.iter_rows(values_only=True):
                rows.append([cell_str(v) for v in row])
                if len(rows) > MAX_ROWS:
                    raise hk.UserError(f"表超过 {MAX_ROWS} 行，太大了：先筛出要调研的竞品再跑。")
        finally:
            wb.close()
    else:
        raw = path.read_bytes()
        text = None
        if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
            try:
                text = raw.decode("utf-16")
            except UnicodeDecodeError:
                pass
        for enc in ("utf-8-sig", "gb18030"):
            if text is not None:
                break
            try:
                text = raw.decode(enc)
            except UnicodeDecodeError:
                pass
        if text is None:
            raise hk.UserError("CSV 编码认不出：另存为 UTF-8 或 GBK 再试。")
        sample = text[:4096]
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
        except csv.Error:
            dialect = csv.excel
        rows = [[cell_str(c) for c in r] for r in csv.reader(io.StringIO(text), dialect)]
    return path, rows


def split_feats(s):
    out, seen = [], set()
    for p in SEP.split(str(s or "")):
        t = p.strip().strip("。.·-—_/ ")
        if not t:
            continue
        n = feat_norm(t)
        if not n or n in ("无", "暂无", "na", "n/a", "没有"):
            continue
        if n in seen:
            continue
        seen.add(n)
        out.append((n, t))
    return out


def split_list(s):
    out, seen = [], set()
    for p in SEP.split(str(s or "")):
        t = re.sub(r"\s+", " ", p).strip().strip("。.·-—_/ ")
        if not t:
            continue
        n = feat_norm(t)
        if not n or n in ("无", "暂无", "na", "n/a", "没有"):
            continue
        if n in seen:
            continue
        seen.add(n)
        out.append(t)
    return out


def parse_price(v):
    s = unicodedata.normalize("NFKC", str(v or "")).strip()
    if not s:
        return {"status": "empty", "value": None, "note": "价格空着"}
    low = s.lower()
    if any(k in low for k in ("面议", "询价", "电议", "议价", "待定", "未公开", "暂未公开",
                              "不详", "联系客服", "价格私聊")) or low in ("na", "n/a", "-", "—", "/", "无"):
        return {"status": "unknown", "value": None, "note": "价格面议/未公开"}
    if "免费" in low or low in ("free", "0", "0元"):
        return {"status": "ok", "value": 0.0, "note": "免费", "period": None, "oneoff": False, "seat": False}
    if any(k in low for k in ("$", "美元", "美金", "usd", "欧元", "eur", "日元", "港币", "hkd")):
        return {"status": "bad", "value": None, "note": "外币，先折算成人民币再填"}
    m = re.search(r"\d[\d,]*(?:\.\d+)?", s)
    if not m:
        return {"status": "bad", "value": None, "note": "认不出数字"}
    num = float(m.group().replace(",", ""))
    mul = 1.0
    if "亿" in s:
        mul = 1e8
    elif "万" in s:
        mul = 1e4
    elif "千" in s:
        mul = 1e3
    val = num * mul
    period = None
    if re.search(r"(?:/|每|一)\s*月|月费|月付|月租|/mo|per\s*month", s, re.I):
        period = "月"
        val *= 12
    elif re.search(r"(?:/|每|一)\s*年|年费|年付|/yr|per\s*year", s, re.I):
        period = "年"
    oneoff = bool(re.search(r"一次性|买断|永久|终身", s))
    seat = bool(re.search(r"/\s*人|每\s*人|席位|坐席|账号|账户|/seat|per\s*seat", s, re.I))
    return {"status": "ok", "value": round(val, 2), "note": "", "period": period,
            "oneoff": oneoff, "seat": seat}


def parse_score(v):
    s = unicodedata.normalize("NFKC", str(v or "")).strip()
    if not s:
        return None, "empty"
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if not m:
        return None, "bad"
    return float(m.group()), "ok"


def score_scale(vals):
    if not vals:
        return None
    mx = max(vals)
    frac5 = sum(1 for v in vals if v <= 5) / len(vals)
    if mx <= 5:
        return 5
    if frac5 >= 0.8:
        return 5
    if mx <= 10:
        return 10
    if mx <= 100:
        return 100
    return None


def parse_volume(v):
    s = unicodedata.normalize("NFKC", str(v or "")).strip().replace(",", "")
    if not s or s in ("-", "—", "/"):
        return None, "empty"
    nums = re.findall(r"\d+(?:\.\d+)?", s)
    if not nums:
        return None, "bad"
    mul = 1.0
    if "亿" in s:
        mul = 1e8
    elif "万" in s:
        mul = 1e4
    elif "千" in s:
        mul = 1e3
    if len(nums) >= 2 and re.search(r"\d\s*[-~—至]\s*\d", s):
        val = (float(nums[0]) + float(nums[1])) / 2 * mul
    else:
        val = float(nums[0]) * mul
    return round(val, 2), "ok"


def parse_table(rows):
    hi, cols = find_header(rows)
    items, skipped, seen = [], 0, {}
    for i in range(hi + 1, len(rows)):
        raw = rows[i]
        if not any(cell_str(c).strip() for c in raw):
            continue

        def g(key):
            j = cols.get(key)
            if j is None or j >= len(raw):
                return ""
            return cell_str(raw[j]).strip()

        name = g("name")
        if not name:
            skipped += 1
            continue
        mine_flag = False
        if MINE_BRACKET.search(name):
            mine_flag = True
            name = MINE_BRACKET.sub("", name).strip()
        note = g("note")
        mine_col = g("mine")
        text = nz(note) + " " + nz(mine_col)
        if re.search(r"我方|本家|自家|我们|自营|ours", text) or nz(mine_col) in ("是", "1", "y", "yes", "true", "√"):
            mine_flag = True
        feats = split_feats(g("features"))
        price = parse_price(g("price"))
        score, score_st = parse_score(g("score"))
        volume, volume_st = parse_volume(g("volume"))
        it = {
            "row": i + 1, "name": name, "mine": mine_flag,
            "price_raw": g("price"), "price": price["value"], "price_status": price["status"],
            "price_note": price["note"], "price_period": price.get("period"),
            "price_oneoff": price.get("oneoff", False), "price_seat": price.get("seat", False),
            "features_raw": g("features"), "feats": feats, "feat_norms": {n for n, _ in feats},
            "customers": split_list(g("customer")),
            "channels": split_list(g("channel")),
            "volume_raw": g("volume"), "volume": volume, "volume_status": volume_st,
            "score_raw": g("score"), "score": score, "score_status": score_st,
            "pros": g("pros"), "cons": g("cons"), "note": note,
        }
        it["customer_norms"] = {feat_norm(c) for c in it["customers"]}
        base = name
        k = seen.get(base, 0) + 1
        seen[base] = k
        if k > 1:
            it["name"] = f"{base}（{k}）"
            it["dup"] = True
        items.append(it)
    return hi, cols, items, skipped


def mark_mine(items, ours):
    if ours:
        for it in items:
            it["mine"] = False
        key = nz(ours)
        hit = [it for it in items if key == nz(it["name"])]
        if not hit:
            hit = [it for it in items if key in nz(it["name"])]
        if not hit:
            names = "、".join(it["name"] for it in items)
            raise hk.UserError(f"在表里找不到「{ours}」。表里的竞品有：{names}")
        if len(hit) > 1:
            names = "、".join(it["name"] for it in hit)
            raise hk.UserError(f"「{ours}」对上了 {len(hit)} 家：{names}。写全名再试。")
        hit[0]["mine"] = True
        return []
    auto = [it for it in items if it["mine"]]
    if len(auto) > 1:
        for it in auto[1:]:
            it["mine"] = False
        return [f"有 {len(auto)} 行标了我方，只按第一行「{auto[0]['name']}」算"]
    return []


def load(f, ours=None):
    path, rows = read_table(f)
    hi, cols, items, skipped = parse_table(rows)
    miss = [k for k in ("name", "features") if k not in cols]
    if miss:
        raise hk.UserError("表里没认出这几列：" + "、".join(HEAD_HELP[k] for k in miss) +
                           "。改好列名再跑，或者先跑 sample 看示例表的样子。")
    if not items:
        raise hk.UserError("表里没有数据行：竞品名一列是空的，或者只有表头。")
    if not any(it["feats"] for it in items):
        raise hk.UserError("功能列全是空的，做不了功能矩阵：至少给每家填 1 个功能，多个用分号隔开。")

    extra = mark_mine(items, ours)
    d = {"file": path, "cols": cols, "items": items, "skipped": skipped}
    d["scale"] = score_scale([it["score"] for it in items if it["score"] is not None])
    notes = list(extra)
    if skipped:
        notes.append(f"{skipped} 行没写竞品名，已跳过")
    dups = [it["name"] for it in items if it.get("dup")]
    if dups:
        notes.append(f"重名竞品 {len(dups)} 个，已加序号：{'、'.join(dups)}")
    if "price" not in cols:
        notes.append("整表没认出价格列，定位和价格带机会略过")
    else:
        unk = [it for it in items if it["price_status"] == "unknown"]
        if unk:
            names = "、".join(it["name"] for it in unk)
            notes.append(f"价格面议/未公开 {len(unk)} 家（{names}），不进定位四象限")
        badp = [it for it in items if it["price_status"] == "bad"]
        if badp:
            names = "、".join(it["name"] for it in badp)
            notes.append(f"价格认不出 {len(badp)} 家（{names}），按未知处理")
    if "score" not in cols:
        notes.append("整表没认出评分列，评分对比略过")
    elif not any(it["score"] is not None for it in items):
        notes.append("评分列全是空的，不参与评分对比")
    else:
        sc = d["scale"]
        if sc is None:
            notes.append("评分制式认不出（不是 5 / 10 / 100 分制），按原值算，别横向比")
        else:
            badsc = [it for it in items if it["score"] is not None and (it["score"] < 0 or it["score"] > sc)]
            if badsc:
                names = "、".join(it["name"] for it in badsc)
                notes.append(f"评分超出 {sc} 分制 {len(badsc)} 家（{names}），不参与对比")
    emptyf = [it["name"] for it in items if not it["feats"]]
    if emptyf:
        notes.append(f"功能列空着 {len(emptyf)} 家（{'、'.join(emptyf)}），覆盖率按 0 算")
    if not any(it["mine"] for it in items):
        notes.append("没标出我方：备注里写「我方」或用 --ours 指定，差距分析会略过")
    d["notes"] = notes
    return d


# ---------- 分析 ----------

def positioning(d, cov):
    placed = [it for it in d["items"] if it["price"] is not None]
    if len(placed) < 2:
        return {"ok": False, "placed": placed,
                "note": f"能定位的竞品只有 {len(placed)} 家（面议/未填的不算），样本不足，不划四象限"}
    medp = statistics.median([it["price"] for it in placed])
    medc = statistics.median([cov[it["name"]] for it in placed])
    for it in placed:
        it["quadrant"] = ("高价" if it["price"] >= medp else "低价") + \
                         ("高配" if cov[it["name"]] >= medc else "低配")
    quads = {"高价高配": [], "高价低配": [], "低价高配": [], "低价低配": []}
    for it in placed:
        quads[it["quadrant"]].append(it)
    return {"ok": True, "placed": placed, "medp": medp, "medc": medc, "quads": quads,
            "excluded": [it for it in d["items"] if it["price"] is None],
            "note": f"分界用本次样本中位数：价格 {money(medp)} 元/年，功能覆盖率 {pct(medc)}"}


def gap_analysis(d, cov, ours, all_norm, disp, owners):
    if not ours:
        return {"ok": False, "rows": [], "feature_rows": [],
                "note": "没认出我方（备注里写「我方」或用 --ours 指定），差距分析略过。"}
    rivals = [it for it in d["items"] if it is not ours]
    if not rivals:
        return {"ok": False, "rows": [], "feature_rows": [],
                "note": "表里只有我方，没有可比竞品，差距分析做不了。"}
    scale = d["scale"]

    def vscore(it):
        s = it["score"]
        if s is None or s < 0 or (scale and s > scale):
            return None
        return s

    dims = [
        {"label": "价格竞争力（越低越强）", "get": lambda it: it["price"],
         "fmt": lambda v: money(v) + " 元", "gapfmt": lambda a: money(a) + " 元", "lower": True},
        {"label": "功能覆盖率", "get": lambda it: cov[it["name"]],
         "fmt": pct, "gapfmt": lambda a: pct(a) + "（百分点）", "lower": False},
        {"label": "口碑评分", "get": vscore,
         "fmt": lambda v: f"{v:.1f} 分", "gapfmt": lambda a: f"{a:.1f} 分", "lower": False},
        {"label": "月活/销量", "get": lambda it: it["volume"],
         "fmt": compact, "gapfmt": compact, "lower": False},
        {"label": "渠道数", "get": lambda it: len(it["channels"]),
         "fmt": lambda v: f"{v} 个", "gapfmt": lambda a: f"{a} 个", "lower": False},
        {"label": "目标人群数", "get": lambda it: len(it["customers"]),
         "fmt": lambda v: f"{v} 类", "gapfmt": lambda a: f"{a} 类", "lower": False},
    ]
    rows = []
    for dim in dims:
        mv = dim["get"](ours)
        rv = [(it, dim["get"](it)) for it in rivals if dim["get"](it) is not None]
        if mv is None or not rv:
            continue
        bit, bv = (min if dim["lower"] else max)(rv, key=lambda x: x[1])
        rows.append({"label": dim["label"], "mine": dim["fmt"](mv),
                     "best": f"{bit['name']}（{dim['fmt'](bv)}）",
                     "gap": dim["gapfmt"](abs(mv - bv)),
                     "verdict": verdict_of(mv, bv, dim["lower"])})

    frows = []
    for n in all_norm:
        if n in ours["feat_norms"]:
            continue
        who = owners[n]
        frows.append({"name": disp[n], "owners": "、".join(who), "count": len(who),
                      "advice": "可补齐" if len(who) >= 2 else "暂不跟"})
    frows.sort(key=lambda r: (0 if r["advice"] == "可补齐" else 1, -r["count"], r["name"]))
    return {"ok": True, "rows": rows, "feature_rows": frows, "note": ""}


def opportunities(d, all_norm, disp, owners, cov, ours, pos):
    items = d["items"]
    n = len(items)
    out = {"feature": [], "price": [], "segment": []}

    # 1) 功能空白：缺点共识 + 只有一家有的稀缺功能
    cons = [(it, it["cons"]) for it in items if it["cons"]]
    vocab = [disp[x] for x in all_norm] + list(EXTRA)
    seen_kw, hits = set(), []
    for kw in vocab:
        k = feat_norm(kw)
        if not k or k in seen_kw or len(k) < 2 or k in SKIP_KW:
            continue
        seen_kw.add(k)
        who = [it for it, txt in cons if k in feat_norm(txt)]
        if len(who) >= 2:
            hits.append((len(who), len(kw), kw, who))
    hits.sort(key=lambda x: (-x[0], -x[1]))
    for cnt, _, kw, who in hits[:2]:
        out["feature"].append({
            "title": f"「{kw}」被 {cnt} 家竞品的缺点提到，是共识短板",
            "evidence": "缺点原文：" + "；".join(f"{it['name']}「{it['cons']}」" for it in who),
            "action": f"先确认「{kw}」是不是客户选型时的硬指标；是就补到可用级，并在对比页直接打这一点。",
        })

    if ours:
        uniq = []
        for x in all_norm:
            if x in ours["feat_norms"] or len(owners[x]) != 1:
                continue
            owner = next(it for it in items if it["name"] == owners[x][0])
            uniq.append((cov[owner["name"]], disp[x], owners[x][0]))
        uniq.sort(key=lambda t: (-t[0], t[1]))
        for c, name, owner in uniq:
            if len(out["feature"]) >= 3:
                break
            out["feature"].append({
                "title": f"「{name}」表内只有 {owner} 有，我方没有",
                "evidence": f"{owner} 的核心功能里有「{name}」，它覆盖率 {pct(c)}；表里其余 {n - 1} 家都没填这一项。",
                "action": "问 3 个目标客户要不要；要就评估自建或合作，不要就明确写进「暂不跟」，别被单点功能牵着走。",
            })
    if not out["feature"]:
        out["feature"].append({
            "title": "表内没看出明显的功能空白",
            "evidence": "所有功能至少 2 家都有，缺点里也没有重复出现的短板。",
            "action": "补上更多竞品，或者把缺点写细一点（写清「缺什么」而不是「不好用」）再跑。",
        })

    # 2) 价格带空白
    placed = sorted([it for it in items if it["price"] is not None], key=lambda it: it["price"])
    vals = sorted({it["price"] for it in placed})

    def names_at(v):
        return "、".join(it["name"] for it in placed if it["price"] == v)

    if len(vals) >= 2:
        lo, hi = max(zip(vals, vals[1:]), key=lambda p: p[1] - p[0])
        ratio = f"{hi / lo:.1f} 倍" if lo > 0 else "—"
        out["price"].append({
            "title": f"{money(lo)}–{money(hi)} 元/年之间没有竞品定价",
            "evidence": f"相邻两档是 {names_at(lo)}（{money(lo)}）和 {names_at(hi)}（{money(hi)}），"
                        f"空档 {money(hi - lo)} 元（{ratio}）。",
            "action": "评估在这个空档做一档中间套餐：功能砍到六成、价格落在空档中部，先小范围试卖。",
        })
        if vals[0] >= 500:
            out["price"].append({
                "title": f"0–{money(vals[0])} 元/年的低价/免费带没有竞品",
                "evidence": f"表里最低价是 {names_at(vals[0])} 的 {money(vals[0])} 元/年，再往下没人做。",
                "action": "如果目标客户对价格敏感，可以做免费版或低价版获客，用增值功能转付费。",
            })
    if not out["price"]:
        out["price"].append({
            "title": "价格信息不足，判断不了价格带空白",
            "evidence": "能认出具体价格的竞品不到 2 家（面议、空着、认不出的都不算）。",
            "action": "把价格换成具体数字或「99元/月」这样的写法再跑。",
        })

    # 3) 人群空白
    seg = {}
    for it in items:
        for c in it["customers"]:
            k = feat_norm(c)
            if k not in seg:
                seg[k] = [c, []]
            seg[k][1].append(it)
    mine_cust = ours["customer_norms"] if ours else set()
    add = sorted([(v[0], v[1]) for k, v in seg.items() if k not in mine_cust and len(v[1]) >= 2],
                 key=lambda x: (-len(x[1]), x[0]))
    niche = sorted([(v[0], v[1]) for k, v in seg.items() if k not in mine_cust and len(v[1]) == 1],
                   key=lambda x: (-cov[x[1][0]["name"]], x[0]))
    for name, who in add[:2]:
        out["segment"].append({
            "title": f"「{name}」有 {len(who)} 家在做，我方没覆盖",
            "evidence": "目标客户里写到这一类的：" + "、".join(it["name"] for it in who),
            "action": "评估进入成本：现成功能能不能服务、要不要改话术；先找 2 个这类客户聊。",
        })
    for name, who in niche[:max(1, 3 - len(out["segment"]))]:
        out["segment"].append({
            "title": f"「{name}」只有 {who[0]['name']} 在打，是细分空白",
            "evidence": f"表内只有 {who[0]['name']} 把它写进目标客户（覆盖率 {pct(cov[who[0]['name']])}）。",
            "action": "判断这个人群够不够大、获客贵不贵；够就做一套针对性的方案和话术。",
        })
    if not out["segment"]:
        out["segment"].append({
            "title": "目标客户信息不足，给不出人群空白",
            "evidence": "目标客户列空着，或者所有竞品写的都是同一类客户。",
            "action": "把每家的目标客户写具体（行业、规模、角色）再跑。",
        })
    return out


def analyze(d):
    items = d["items"]
    disp, order, all_norm = {}, {}, []
    for it in items:
        for nm, v in it["feats"]:
            if nm not in disp:
                disp[nm] = v
                order[nm] = len(order)
                all_norm.append(nm)
    owners = {nm: [it["name"] for it in items if nm in it["feat_norms"]] for nm in all_norm}
    all_norm.sort(key=lambda nm: (-len(owners[nm]), order[nm]))
    cov = {it["name"]: (len(it["feat_norms"]) / len(all_norm) if all_norm else 0.0) for it in items}
    ours = next((it for it in items if it["mine"]), None)
    uniq = [(disp[nm], owners[nm][0]) for nm in all_norm if len(owners[nm]) == 1]
    if ours:
        uniq.sort(key=lambda x: 0 if x[1] != ours["name"] else 1)
    missing = [nm for nm in all_norm if ours and nm not in ours["feat_norms"]]
    ranked = sorted(items, key=lambda it: (-cov[it["name"]], it["name"]))
    rank = next((i + 1 for i, it in enumerate(ranked) if ours and it["name"] == ours["name"]), None)
    pos = positioning(d, cov)
    gap = gap_analysis(d, cov, ours, all_norm, disp, owners)
    opps = opportunities(d, all_norm, disp, owners, cov, ours, pos)
    res = {"items": items, "ours": ours, "cov": cov, "all": all_norm, "disp": disp,
           "owners": owners, "uniq": uniq, "missing": missing, "rank": rank,
           "top": ranked[0] if ranked else None, "pos": pos, "gap": gap, "opps": opps,
           "warns": len(d["notes"])}
    res["bullets"] = summary_bullets(d, res)
    return res


def summary_bullets(d, res):
    items, ours, cov = res["items"], res["ours"], res["cov"]
    n = len(items)
    b = []
    if ours:
        b.append(f"样本 {n} 家竞品，功能标签 {len(res['all'])} 项；我方是「{ours['name']}」，"
                 f"价格 {ours['price_raw'] or '—'}，功能覆盖率 {pct(cov[ours['name']])}。")
    else:
        b.append(f"样本 {n} 家竞品，功能标签 {len(res['all'])} 项；表里没标出我方，差距分析略过。")
    top = res["top"]
    if top:
        line = f"功能覆盖最高的是「{top['name']}」（{pct(cov[top['name']])}，{len(top['feats'])} 项）"
        if ours:
            diff = cov[top["name"]] - cov[ours["name"]]
            if diff > 0:
                line += f"；我方排第 {res['rank']}/{n}，落后最高 {diff * 100:.1f} 个百分点"
            else:
                line += f"；我方排第 {res['rank']}/{n}，并列第一"
        b.append(line + "。")
    pos = res["pos"]
    if pos["ok"]:
        if ours and ours.get("quadrant"):
            b.append(f"定位：我方落在{ours['quadrant']}（价格 {money(ours['price'])} 元/年，"
                     f"覆盖率 {pct(cov[ours['name']])}；样本中位价 {money(pos['medp'])} 元、中位覆盖率 {pct(pos['medc'])}）。")
        else:
            b.append(f"定位：按样本中位价 {money(pos['medp'])} 元/年、中位覆盖率 {pct(pos['medc'])} 划四象限。")
    else:
        b.append("定位：" + pos["note"] + "。")
    gap = res["gap"]
    if gap["ok"]:
        behind = [r["label"] for r in gap["rows"] if r["verdict"] == "落后"]
        lead = [r["label"] for r in gap["rows"] if r["verdict"] == "领先"]
        b.append("差距：" + (f"落后 {'、'.join(behind)}" if behind else "没有明显落后的维度") +
                 ("；领先 " + "、".join(lead) if lead else "") + "。")
    else:
        b.append("差距：" + gap["note"])
    o = res["opps"]
    first = (o["feature"] + o["price"] + o["segment"])[0]
    b.append(f"机会：功能 {len(o['feature'])} 条、价格带 {len(o['price'])} 条、人群 {len(o['segment'])} 条；"
             f"优先看：{first['title']}。")
    if d["notes"]:
        b.append(f"数据提醒 {len(d['notes'])} 条（面议、空值、超范围评分等），报告的「数据来源与局限」里逐条写明。")
    return b


# ---------- Excel ----------

def _x_title(ws, text, sub, ncols):
    from openpyxl.styles import Alignment, Font
    ws.cell(1, 1, text).font = Font(bold=True, size=14)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(1, ncols))
    if sub:
        ws.cell(2, 1, sub).font = Font(size=9, color="666666")
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max(1, ncols))
    ws.row_dimensions[1].height = 22


def _x_head(ws, r, headers, widths, fill="DCE6F1"):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, (h, w) in enumerate(zip(headers, widths), 1):
        c = ws.cell(r, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=fill)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(j)].width = w


def _x_row(ws, r, values, bold=False, fill=None, fmts=None):
    from openpyxl.styles import Alignment, Font, PatternFill
    for j, v in enumerate(values, 1):
        c = ws.cell(r, j, v)
        c.alignment = Alignment(vertical="top", wrap_text=True)
        if bold:
            c.font = Font(bold=True)
        if fill:
            c.fill = PatternFill("solid", fgColor=fill)
        if fmts and j <= len(fmts) and fmts[j - 1]:
            c.number_format = fmts[j - 1]


def _price_text(it):
    if it["price_status"] != "ok":
        return "—"
    v = it["price"]
    if v == 0:
        return "免费"
    t = money(v) + " 元/年"
    if it["price_period"] == "月":
        t += "（月付×12）"
    if it["price_oneoff"]:
        t += "（一次性）"
    if it.get("price_seat"):
        t += "（按席位）"
    return t


def write_xlsx(out, d, res):
    from openpyxl import Workbook
    from openpyxl.styles import Font

    items, ours, cov = d["items"], res["ours"], res["cov"]
    wb = Workbook()

    # 概览
    ws = wb.active
    ws.title = "概览"
    _x_title(ws, "竞品概览", f"{len(items)} 家竞品　｜　来源：{d['file'].name}　｜　本机生成，不联网", 11)
    head = ["竞品", "是否我方", "价格（原文）", "年化价", "功能数", "功能覆盖率",
            "口碑评分", "月活/销量", "目标客户", "渠道", "优点 / 缺点"]
    _x_head(ws, 3, head, [22, 9, 20, 16, 8, 11, 9, 12, 28, 22, 40])
    r = 4
    for it in items:
        _x_row(ws, r, [
            it["name"], "我方" if it["mine"] else "",
            it["price_raw"] or "—", _price_text(it), len(it["feats"]),
            pct(cov[it["name"]]),
            f"{it['score']:.1f}" if it["score"] is not None else "—",
            compact(it["volume"]) if it["volume"] is not None else (it["volume_raw"] or "—"),
            "、".join(it["customers"]) or "—", "、".join(it["channels"]) or "—",
            "优点：" + (it["pros"] or "—") + "\n缺点：" + (it["cons"] or "—"),
        ], fill="E2EFDA" if it["mine"] else None)
        r += 1
    ws.freeze_panes = "A4"

    # 功能矩阵
    ws = wb.create_sheet("功能矩阵")
    _x_title(ws, "功能矩阵", f"{len(res['all'])} 项功能 × {len(items)} 家竞品；√ = 表里填了这一项，空 = 没填", len(items) + 3)
    head = ["功能"] + [it["name"] for it in items] + ["拥有家数", "我方"]
    _x_head(ws, 3, head, [24] + [13] * len(items) + [10, 8])
    r = 4
    for nm in res["all"]:
        _x_row(ws, r, [res["disp"][nm]] + ["√" if nm in it["feat_norms"] else "" for it in items] +
               [len(res["owners"][nm]), "√" if ours and nm in ours["feat_norms"] else "—"])
        r += 1
    ws.freeze_panes = "B4"

    # 定位
    ws = wb.create_sheet("定位")
    pos = res["pos"]
    _x_title(ws, "定位：价格 × 功能覆盖率", pos["note"], 5)
    if pos["ok"]:
        _x_head(ws, 4, ["", f"高配（覆盖率 ≥ {pct(pos['medc'])}）", f"低配（< {pct(pos['medc'])}）"], [24, 34, 34])
        for i, qx in enumerate(("高价", "低价"), 5):
            _x_row(ws, i, [f"{qx}（{'≥' if qx == '高价' else '<'} {money(pos['medp'])} 元/年）",
                           "、".join(x["name"] for x in pos["quads"][qx + "高配"]) or "—",
                           "、".join(x["name"] for x in pos["quads"][qx + "低配"]) or "—"], bold=False)
        _x_head(ws, 8, ["竞品", "年化价（元）", "功能覆盖率", "象限", "判断依据"], [22, 16, 12, 12, 52])
        r = 9
        for it in pos["placed"]:
            basis = (f"价格{'高于' if it['price'] >= pos['medp'] else '低于'}中位 {money(pos['medp'])} 元；"
                     f"覆盖率{'高于' if cov[it['name']] >= pos['medc'] else '低于'}中位 {pct(pos['medc'])}")
            _x_row(ws, r, [it["name"], it["price"], cov[it["name"]], it.get("quadrant", ""), basis],
                   fill="E2EFDA" if it["mine"] else None, fmts=[None, "#,##0", "0.0%", None, None])
            r += 1
        r += 1
        if pos["excluded"]:
            ws.cell(r, 1, "未进定位（价格面议/未填/认不出）：" + "、".join(it["name"] for it in pos["excluded"]))
            ws.cell(r, 1).font = Font(size=9, color="666666")
        for col, w in zip("ABCDE", (22, 20, 20, 12, 44)):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A9"
    else:
        ws.cell(4, 1, pos["note"]).font = Font(size=10)
        r = 6
        _x_head(ws, r, ["竞品", "价格（原文）", "功能覆盖率"], [22, 22, 14])
        r += 1
        for it in items:
            _x_row(ws, r, [it["name"], it["price_raw"] or "—", cov[it["name"]]], fmts=[None, None, "0.0%"])
            r += 1

    # 差距
    ws = wb.create_sheet("差距分析")
    gap = res["gap"]
    _x_title(ws, "差距分析", "「可补齐」= 2 家以上都有；「暂不跟」= 只有 1 家有，可能是人家的独家卖点", 7)
    if gap["ok"]:
        _x_head(ws, 3, ["类型", "维度 / 功能", "我方", "最好竞品", "差距", "判断", "说明"],
                [10, 24, 16, 26, 18, 8, 34])
        r = 4
        for row in gap["rows"]:
            _x_row(ws, r, ["维度", row["label"], row["mine"], row["best"], row["gap"], row["verdict"],
                           "越低越有优势" if "价格" in row["label"] else "越高越好"])
            r += 1
        for row in gap["feature_rows"]:
            _x_row(ws, r, [row["advice"], row["name"], "有" if ours and feat_norm(row["name"]) in ours["feat_norms"] else "没有",
                           row["owners"], f"{row['count']} 家有", "", "覆盖率差这一项"],
                   fill="FFF2CC" if row["advice"] == "暂不跟" else None)
            r += 1
        if not gap["rows"] and not gap["feature_rows"]:
            ws.cell(r, 1, "没有可比的维度数据（价格、评分、销量都缺），维度差距算不了。").font = Font(size=9, color="666666")
        ws.freeze_panes = "A4"
    else:
        ws.cell(4, 1, gap["note"]).font = Font(size=10)

    # 机会点
    ws = wb.create_sheet("机会点")
    _x_title(ws, "机会点", "功能空白 / 价格带空白 / 人群空白，每条都带证据", 4)
    _x_head(ws, 3, ["类型", "机会", "证据", "建议动作"], [12, 44, 62, 44])
    r = 4
    for label, key in (("功能空白", "feature"), ("价格带空白", "price"), ("人群空白", "segment")):
        for o in res["opps"][key]:
            _x_row(ws, r, [label, o["title"], o["evidence"], o["action"]])
            r += 1
    ws.freeze_panes = "A4"

    # 口径
    ws = wb.create_sheet("口径")
    _x_title(ws, "口径与局限", "改表前后都值得看一眼", 1)
    lines = [
        "覆盖率 = 该竞品填了的功能数 ÷ 全表功能并集。不是市场占有率，也不代表功能做得好不好。",
        "功能按分号、顿号、逗号、斜杠、换行拆开；同义写法（AI客服 / 智能客服）不自动合并，需要人工统一。",
        "价格统一折成年化：月付 × 12；一次性买断按原数；按人/席位的报价只取单价，没有乘人数。",
        "面议、空着、认不出外币的价格不进定位和价格带分析。",
        "定位分界用本次样本的价格和覆盖率中位数，不是行业标准；样本少于 4 家时四象限只能当参考。",
        "评分先判断整表制式（5 / 10 / 100 分制），超出范围的值不参与对比；不同来源的评分不能直接横比。",
        "差距里的「可补齐 / 暂不跟」是按有多少家具备推断的，不是真实研发成本，落地前要问研发。",
        "全部只按用户给的表算，不联网、不抓数据、不调模型；市场结论请用真实数据复核。",
    ]
    for i, t in enumerate(lines, 3):
        ws.cell(i, 1, "· " + t).alignment = _wrap()
        ws.column_dimensions["A"].width = 110

    wb.save(str(out))


def _wrap():
    from openpyxl.styles import Alignment
    return Alignment(vertical="top", wrap_text=True)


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
        if head:
            from docx.oxml import OxmlElement
            from docx.oxml.ns import qn
            trpr = t.rows[0]._tr.get_or_add_trPr()
            th = OxmlElement("w:tblHeader")
            th.set(qn("w:val"), "true")
            trpr.append(th)
        self.p(after=4)
        return t

    def save(self, out):
        self.d.save(str(out))


def docx_build(out, d, res):
    w = Doc()
    items, ours, cov, pos, gap = d["items"], res["ours"], res["cov"], res["pos"], res["gap"]
    w.p("竞品调研报告", 20, "黑体", True, center=True, after=2)
    sub = f"{d['file'].name}　｜　{len(items)} 家竞品"
    if ours:
        sub += f"　｜　我方：{ours['name']}"
    sub += "　｜　本机生成，不联网、不抓数据"
    w.p(sub, 9, color=(110, 110, 110), center=True, after=10)

    w.h("一、结论摘要")
    for b in res["bullets"]:
        w.p("· " + b, 10.5)

    w.h("二、竞品概览")
    head = ["竞品", "价格（原文）", "年化价", "功能数", "覆盖率", "评分", "月活/销量", "目标客户", "渠道"]
    rows = []
    for it in items:
        rows.append([
            it["name"] + ("（我方）" if it["mine"] else ""),
            it["price_raw"] or "—",
            money(it["price"]) if it["price"] is not None else "—",
            str(len(it["feats"])),
            pct(cov[it["name"]]),
            f"{it['score']:.1f}" if it["score"] is not None else "—",
            compact(it["volume"]) if it["volume"] is not None else (it["volume_raw"] or "—"),
            "、".join(it["customers"]) or "—",
            "、".join(it["channels"]) or "—",
        ])
    w.table(head, rows, [2.4, 2.2, 1.6, 1.0, 1.2, 0.9, 1.7, 2.8, 2.4], size=8)
    w.hint("年化价：月付 × 12；面议、空着、外币认不出的写「—」，不进定位和价格带分析。")

    w.h("三、功能矩阵")
    head = ["功能"] + [it["name"] for it in items] + ["拥有家数"]
    rows = []
    for nm in res["all"]:
        rows.append([res["disp"][nm]] +
                    ["√" if nm in it["feat_norms"] else "" for it in items] +
                    [str(len(res["owners"][nm]))])
    each = max(1.2, (16.0 - 3.8 - 1.4) / max(1, len(items)))
    w.table(head, rows, [3.8] + [each] * len(items) + [1.4], size=8)
    if res["uniq"]:
        s = "、".join(f"{nm}（{owner}）" for nm, owner in res["uniq"][:10])
        if len(res["uniq"]) > 10:
            s += f" 等 {len(res['uniq'])} 项"
        w.p("独有功能（表内只有一家有）：" + s + "。", 10)
    else:
        w.p("独有功能：没有，所有功能都至少两家具备。", 10)
    if ours:
        miss = [res["disp"][nm] for nm in res["missing"]]
        if miss:
            w.p(f"我方缺的功能（{len(miss)} 项）：" + "、".join(miss) + "。", 10)
        else:
            w.p("我方把表里的功能都覆盖了。", 10)
    else:
        w.p("表里没标出我方，缺失功能不列；在备注里写「我方」或用 --ours 指定即可。", 10)

    w.h("四、定位：价格 × 功能覆盖率")
    if pos["ok"]:
        w.table(["", f"高配（覆盖率 ≥ {pct(pos['medc'])}）", f"低配（< {pct(pos['medc'])}）"],
                [[f"高价（≥ {money(pos['medp'])} 元/年）",
                  "、".join(x["name"] for x in pos["quads"]["高价高配"]) or "—",
                  "、".join(x["name"] for x in pos["quads"]["高价低配"]) or "—"],
                 [f"低价（< {money(pos['medp'])} 元/年）",
                  "、".join(x["name"] for x in pos["quads"]["低价高配"]) or "—",
                  "、".join(x["name"] for x in pos["quads"]["低价低配"]) or "—"]],
                [3.4, 6.4, 6.4], size=9)
        head = ["竞品", "年化价（元）", "功能覆盖率", "象限", "判断依据"]
        rows = []
        for it in pos["placed"]:
            basis = (f"价格{'高于' if it['price'] >= pos['medp'] else '低于'}中位 {money(pos['medp'])} 元；"
                     f"覆盖率{'高于' if cov[it['name']] >= pos['medc'] else '低于'}中位 {pct(pos['medc'])}")
            rows.append([it["name"] + ("（我方）" if it["mine"] else ""),
                         money(it["price"]), pct(cov[it["name"]]), it.get("quadrant", ""), basis])
        w.table(head, rows, [3.4, 2.6, 2.4, 2.4, 5.4], size=8)
        w.hint(pos["note"] + "。面议、未填价格的 " + str(len(pos["excluded"])) + " 家不参与分象限。")
    else:
        w.p(pos["note"] + "。", 10.5)

    w.h("五、差距分析")
    if gap["ok"]:
        if gap["rows"]:
            w.table(["维度", "我方", "最好竞品", "差距", "判断"],
                    [[r["label"], r["mine"], r["best"], r["gap"], r["verdict"]] for r in gap["rows"]],
                    [3.2, 3.4, 4.4, 3.0, 2.0], size=8.5)
        else:
            w.p("没有可比的维度数据（价格、评分、销量都缺），维度差距算不了。", 10)
        behind = [r["label"] for r in gap["rows"] if r["verdict"] == "落后"]
        lead = [r["label"] for r in gap["rows"] if r["verdict"] == "领先"]
        w.p("竞品领先的维度：" + ("、".join(behind) if behind else "没有，这些维度我方都不落后") + "。", 10)
        w.p("我方领先的维度：" + ("、".join(lead) if lead else "没有") + "。", 10)
        if gap["feature_rows"]:
            w.p("差在哪些功能：", 10.5, bold=True, before=4)
            w.table(["功能", "拥有竞品", "建议"],
                    [[r["name"], r["owners"], r["advice"]] for r in gap["feature_rows"]],
                    [5.0, 7.4, 3.8], size=8.5)
            w.hint("「可补齐」= 2 家以上都有，属于通用能力；「暂不跟」= 只有 1 家有，可能是人家的独家卖点。"
                   "成本是按「多少家在具备」推的，不是真实报价，落地前要问研发。")
        else:
            w.p("表里的功能我方都有，没有功能缺口。", 10)
    else:
        w.p(gap["note"], 10.5)

    w.h("六、机会点")
    for title, key in (("（一）功能空白", "feature"), ("（二）价格带空白", "price"), ("（三）人群空白", "segment")):
        w.p(title, 11, "黑体", True, before=6, after=2)
        for i, o in enumerate(res["opps"][key], 1):
            w.p(f"{i}. {o['title']}", 10.5, bold=True)
            w.p("证据：" + o["evidence"], 9.5, color=(90, 90, 90))
            w.p("建议：" + o["action"], 9.5)

    w.h("七、数据来源与局限")
    w.p(f"数据来源：{d['file'].name}；采用 {len(items)} 行竞品记录，跳过 {d['skipped']} 行（没写竞品名）。", 10)
    for n in d["notes"]:
        w.p("· " + n, 9.5)
    limits = [
        "功能矩阵按功能标签算，多个功能用分号、顿号、逗号、斜杠拆开；同义写法（如「AI客服」和「智能客服」）不会自动合并，需要人工统一。",
        "覆盖率 = 该竞品填了的功能数 ÷ 全表功能并集，不是市场占有率，也不代表功能做得好不好。",
        "定位的分界线是本次样本的价格和覆盖率中位数，不是行业标准；样本少于 4 家时四象限只能当参考。",
        "价格统一折成年化：月付 × 12；按人/席位的报价只取单价，没有乘人数，比较前先统一口径。",
        "差距和机会只基于表里的信息推，没有联网核对，也没有客户访谈；「可补齐 / 暂不跟」是按多少家具备推的，不是真实研发成本。",
        "评分按整表的制式判断（5 / 10 / 100 分制），超范围的值不参与对比；不同来源的评分不能直接横比。",
        "本报告不构成投资、采购或定价建议，对外汇报前请用真实数据复核。",
    ]
    for t in limits:
        w.p("· " + t, 9.5)
    w.p("（本机生成，不联网、不调模型、不上传数据。）", 9, color=(120, 120, 120), before=8)
    w.save(out)


# ---------- 命令 ----------

def print_summary(d, res):
    items, ours, cov = d["items"], res["ours"], res["cov"]
    mine = f"（我方：{ours['name']}）" if ours else "（没标出我方）"
    print(f"读入 {d['file'].name}：{len(items)} 个竞品{mine}，功能标签 {len(res['all'])} 个")
    print(f"\n【功能矩阵】{len(res['all'])} 项功能 × {len(items)} 家")
    top = res["top"]
    if top:
        print(f"  覆盖最高：{top['name']} {pct(cov[top['name']])}（{len(top['feats'])} 项）")
    if ours:
        print(f"  我方：{pct(cov[ours['name']])}（{len(ours['feats'])} 项），排第 {res['rank']}/{len(items)}")
    if res["uniq"]:
        s = "、".join(f"{nm}（{o}）" for nm, o in res["uniq"][:6])
        if len(res["uniq"]) > 6:
            s += " 等"
        print(f"  独有功能（表内只有一家有，含我方）{len(res['uniq'])} 项：{s}")
    if ours:
        can = [x for x in res["gap"]["feature_rows"] if x["advice"] == "可补齐"] if res["gap"]["ok"] else []
        print(f"  我方缺 {len(res['missing'])} 项，其中 {len(can)} 项 2 家以上都有（可补齐）")

    pos = res["pos"]
    print(f"\n【定位】{pos['note']}")
    if pos["ok"]:
        if ours and ours.get("quadrant"):
            print(f"  我方 {ours['quadrant']}：{_price_text(ours)}，覆盖 {pct(cov[ours['name']])}")
        for q in ("高价高配", "低价高配", "高价低配", "低价低配"):
            names = [x["name"] for x in pos["quads"][q]]
            print(f"  {q}：{'、'.join(names) if names else '—'}")

    gap = res["gap"]
    if gap["ok"]:
        behind = [r["label"] for r in gap["rows"] if r["verdict"] == "落后"]
        lead = [r["label"] for r in gap["rows"] if r["verdict"] == "领先"]
        print("\n【差距】" + (f"落后：{'、'.join(behind)}" if behind else "没有明显落后的维度") +
              (f"；领先：{'、'.join(lead)}" if lead else ""))
    else:
        print(f"\n【差距】{gap['note']}")

    o = res["opps"]
    print(f"\n【机会】功能 {len(o['feature'])} 条、价格带 {len(o['price'])} 条、人群 {len(o['segment'])} 条")
    for key in ("feature", "price", "segment"):
        if o[key]:
            print(f"  · {o[key][0]['title']}")


def cmd_compare(a):
    d = load(a.file, a.ours)
    res = analyze(d)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_x = hk.new_path(out_dir / "竞品对比.xlsx")
    out_d = hk.new_path(out_dir / "竞品调研报告.docx")
    write_xlsx(out_x, d, res)
    docx_build(out_d, d, res)
    print_summary(d, res)
    print(f"\n已存：{out_x}")
    print(f"已存：{out_d}")
    if d["notes"]:
        print(f"数据提醒 {len(d['notes'])} 条（报告的「数据来源与局限」里逐条写明）：")
        for n in d["notes"][:5]:
            print("  · " + n)
    return 0


def selftest():
    print("引擎自检（不读表）")
    bad = 0
    pc = [("3,600 元/年", 3600.0, "ok"), ("1.2 万/年", 12000.0, "ok"), ("99 元/月", 1188.0, "ok"),
          ("免费", 0.0, "ok"), ("58,000 元/年", 58000.0, "ok"), ("面议", None, "unknown"),
          ("$99/月", None, "bad"), ("便宜", None, "bad"), ("", None, "empty")]
    for raw, want, st in pc:
        p = parse_price(raw)
        okv = want is None or abs((p.get("value") or 0) - want) <= 0.01
        if p["status"] != st or not okv:
            print(f"  ✘ 价格「{raw}」：得 {p}，应为 {want} / {st}")
            bad += 1
    print(f"  ✔ 价格算例 {len(pc)} 个")

    fc = [("A;B；C、D", 4), ("；；", 0), ("无", 0), ("客户管理;客户管理", 1), ("开放 API/私有化", 2)]
    for s, want in fc:
        got = len(split_feats(s))
        if got != want:
            print(f"  ✘ 功能拆分「{s}」：拆出 {got} 项，应为 {want}")
            bad += 1
    print(f"  ✔ 功能拆分 {len(fc)} 个")

    sc = [([4.5, 4.3, 4.2, 4.1, 6, 4.0, 4.4], 5), ([7, 8, 9], 10), ([85, 90], 100), ([], None)]
    for vals, want in sc:
        got = score_scale(vals)
        if got != want:
            print(f"  ✘ 评分制式 {vals}：得 {got}，应为 {want}")
            bad += 1
    print(f"  ✔ 评分制式 {len(sc)} 个")

    if abs(len(split_feats("客户管理;报表")) / len(split_feats("客户管理;报表;移动端;API")) - 0.5) > 1e-9:
        print("  ✘ 覆盖率算错：2 项 / 4 项 应为 50%")
        bad += 1
    if verdict_of(3600, 1188, True) != "落后" or verdict_of(3600, 19800, True) != "领先" \
            or verdict_of(4.5, 4.5, False) != "持平":
        print("  ✘ 领先/落后判断不对")
        bad += 1
    print("  ✔ 覆盖率、象限判断 2 个")

    if bad:
        print(f"结论：{bad} 个算例不对，先别用。")
        return 2
    print("结论：引擎正常，可以 check 表 / compare。")
    return 0


def cmd_check(a):
    if not a.file:
        return selftest()
    try:
        f, rows = read_table(a.file)
        hi, cols, items, skipped = parse_table(rows)
    except hk.UserError as e:
        print(f"✘ {e}")
        print("结论：表头认不出来，先按 SKILL.md 的「表头对照」改列名。")
        return 2

    hard = []
    if "name" not in cols:
        hard.append("缺「竞品名」列（认：竞品名 / 竞品 / 产品名 / 产品名称 / 品牌 / 名称）")
    if "features" not in cols:
        hard.append("缺「核心功能」列（认：核心功能 / 功能 / 卖点 / 功能点）")
    if not items:
        hard.append("表里没有数据行（只有表头，或者竞品名一列全是空的）")
    if hard:
        print(f"检查 {f.name}：")
        for h in hard:
            print(f"  ✘ {h}")
        print("\n结论：结构不对，compare 跑不了。")
        return 2

    mine = next((it for it in items if it["mine"]), None)
    print(f"检查 {f.name}：读到 {len(items)} 个竞品" + (f"（我方：{mine['name']}）" if mine else "") + "\n")
    scale = score_scale([it["score"] for it in items if it["score"] is not None])
    file_msgs = []
    if skipped:
        file_msgs.append(("⚠", f"{skipped} 行没写竞品名，compare 会跳过"))
    if not mine:
        file_msgs.append(("⚠", "没认出哪一行是我方：在备注里写「我方」，或用 --ours 指定；不标的话差距分析会略过"))
    if len(items) < 2:
        file_msgs.append(("⚠", f"只有 {len(items)} 个竞品，做不了对比和定位，建议补到 3 家以上"))
    if "price" not in cols:
        file_msgs.append(("⚠", "整表没认出价格列，compare 只出功能矩阵和差距，不做定位"))
    if "score" not in cols:
        file_msgs.append(("⚠", "整表没认出评分列，评分不参与对比"))
    elif not any(it["score"] is not None for it in items):
        file_msgs.append(("⚠", "评分列全是空的，不参与评分对比"))
    elif scale is None:
        file_msgs.append(("⚠", "评分制式认不出（不是 5 / 10 / 100 分制），按原值算，别横向比"))
    all_feats_empty = not any(it["feats"] for it in items)
    if all_feats_empty:
        file_msgs.append(("✘", "功能列全是空的，做不了功能矩阵：至少给每家填 1 个功能"))

    bad_rows, warn_rows = 0, 0
    for it in items:
        msgs = []
        st = it["price_status"]
        if "price" not in cols:
            pass
        elif st == "unknown":
            msgs.append(("⚠", f"价格写的是「{it['price_raw']}」，不进定位四象限；要定位就换成具体数字（如 3600、1.2万/年、99元/月）"))
        elif st == "empty":
            msgs.append(("⚠", "价格空着，不进定位四象限"))
        elif st == "bad":
            msgs.append(("✘", f"价格「{it['price_raw']}」认不出：{it['price_note']}；填数字或写免费 / 面议"))
        elif it["price"] == 0:
            pass
        elif it["price"] is not None and it["price"] > 100000000:
            msgs.append(("⚠", f"价格折成年化 {money(it['price'])} 元，数字偏大，确认下单位是不是写错了"))

        if "score" not in cols:
            pass
        elif it["score_status"] == "empty":
            msgs.append(("⚠", "评分空着，不参与评分对比"))
        elif it["score_status"] == "bad":
            msgs.append(("✘", f"评分「{it['score_raw']}」认不出：填 4.5 这样的数字"))
        elif scale and (it["score"] < 0 or it["score"] > scale):
            msgs.append(("✘", f"评分 {it['score']:g} 分超出 {scale} 分制（整表按 {scale} 分制判断），"
                               f"改成 {scale} 分以内，或整列统一改 10 分制"))

        if not it["feats"]:
            msgs.append(("⚠", "核心功能是空的，功能覆盖率按 0 算"))
        if "volume" in cols and it["volume_status"] == "bad":
            msgs.append(("⚠", f"月活/销量「{it['volume_raw']}」认不出数字，不进差距分析"))
        if "customer" in cols and not it["customers"]:
            msgs.append(("⚠", "目标客户空着，人群空白会少一条依据"))
        if "channel" in cols and not it["channels"]:
            msgs.append(("⚠", "渠道空着，渠道数对比会偏低"))
        if "cons" in cols and not it["cons"]:
            msgs.append(("⚠", "缺点空着，共识短板和功能机会会少依据"))
        if it.get("dup"):
            msgs.append(("⚠", "和前面重名，矩阵里加了序号"))

        if msgs:
            top = min(msgs, key=lambda m: {"✘": 0, "⚠": 1}.get(m[0], 2))[0]
            if top == "✘":
                bad_rows += 1
            else:
                warn_rows += 1
            print(f"  {top} 第 {it['row']} 行（{it['name']}）：" + "；".join(m[1] for m in msgs))
        else:
            price_t = _price_text(it) if it["price"] is not None else (it["price_raw"] or "—")
            score_t = f"{it['score']:.1f}" if it["score"] is not None else "—"
            vol_t = compact(it["volume"]) if it["volume"] is not None else "—"
            print(f"  ✔ 第 {it['row']} 行（{it['name']}）：价格 {price_t}，功能 {len(it['feats'])} 项，"
                  f"评分 {score_t}，月活/销量 {vol_t}")

    for lvl, text in file_msgs:
        print(f"  {lvl} {text}")
        if lvl == "✘":
            bad_rows += 1
        else:
            warn_rows += 1

    print()
    print(f"问题合计：✘ {bad_rows} 处（要改）、⚠ {warn_rows} 处（建议改）")
    if bad_rows:
        print("结论：先把 ✘ 改掉再 compare；⚠ 不影响出表，但会在报告「数据来源与局限」里写明。")
        return 2
    print("结论：结构没问题，可以 compare；⚠ 不影响出表，但会在报告「数据来源与局限」里写明。")
    return 0


SAMPLE = [
    ("云雀 SCRM", "3,600 元/年", "企微好友管理;群发助手;客户标签;会话存档", "中小电商;本地门店", "官网;代理商",
     "1.8 万", 4.5, "价格低;上手快", "缺自动化营销;报表弱", "我方，本次调研的主体"),
    ("纷享销客", "19,800 元/年", "客户管理;销售漏斗;审批流;报表看板;移动端", "中大型制造;快消", "直销;渠道代理",
     "12 万", 4.3, "功能全;实施能力强", "价格高;上线慢", "老牌 CRM"),
    ("销售易", "面议", "客户管理;销售漏斗;AI 线索评分;开放 API;移动端", "大中型企业;高科技", "直销",
     "9.5 万", 4.2, "可定制;生态好", "价格不透明;交付周期长", "价格要问销售"),
    ("有赞", "12,800 元/年", "商城搭建;会员体系;营销插件;直播带货;分销", "中小电商;品牌商家", "官网;服务商",
     "8 万", 4.1, "开店快;营销工具多", "抽佣高;缺移动端;深度定制难", "电商 SaaS"),
    ("微盟", "58,000 元/年", "商城搭建;会员体系;营销插件;直播带货;广告投放;数据分析", "品牌商家;连锁零售", "直销;服务商",
     "20 万", 6, "广告资源强;大客户经验多", "价格高;绑定生态", "评分填错了，故意留的"),
    ("小店管家", "1,188 元/年", "", "个体商户;小微门店", "应用市场",
     "3,000", 4.0, "便宜;开箱即用", "功能单一;无移动端;无售后", "功能列空着，故意留的"),
    ("经典 CRM 老版本", "88,000 元/年", "客户管理;报表看板", "大型集团;国企", "直销;集成商",
     "5 万", 4.4, "稳定;支持本地部署", "界面老;移动端弱;价格高", "传统本地部署"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "竞品信息示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "竞品信息"
    ws["A1"] = "示例：7 家竞品（数字是编的，只用来试 check / compare）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["竞品名", "价格档", "核心功能", "目标客户", "渠道", "月活/销量", "口碑评分", "优点", "缺点", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if j == 7 and isinstance(v, (int, float)):
                c.number_format = "0.0"
    for j, w in enumerate([16, 15, 44, 20, 16, 10, 9, 24, 26, 24], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"

    ws2 = wb.create_sheet("填表说明")
    tips = [
        "竞品名：一家一行，其中一行写上你方，并在备注里写「我方」（或用 --ours 指定）。",
        "价格档：填具体价格最好，3600、3,600 元/年、99 元/月、1.2 万/年、免费、面议 都认；月付会折成年化。",
        "核心功能：多个用分号（;或；）隔开，也可以用顿号、逗号、斜杠；同义写法请先统一。",
        "目标客户：多个用分号隔开，写行业 + 规模，比如「中小电商;本地门店」。",
        "渠道：官网 / 直销 / 代理商 / 应用市场，多个用分号隔开。",
        "月活/销量：写数字或带「万」的数字（1.8 万、12 万），区间会自动取中值。",
        "口碑评分：整表用同一个制式（5 分制或 10 分制），别混着写。",
        "优点 / 缺点：用分号隔开；缺点写清「缺什么」，功能空白和共识短板靠它。",
        "备注：写「我方」标记自己；其他补充写这里，会进报告的数据提醒。",
        "表头写上面这些词就能认出，括号里的单位会忽略；前 12 行里有表头都行。",
    ]
    for i, t in enumerate(tips, 1):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 90
    wb.save(str(out))
    print(f"已存：{out}")
    print("7 个竞品，其中「云雀 SCRM」是我方（备注里写了「我方」）。")
    print("故意留了 3 处问题，跑 check 会逐条指出来：")
    print("  · 微盟：评分 6 分，超出 5 分制")
    print("  · 小店管家：核心功能是空的")
    print("  · 销售易：价格写「面议」，认不出具体价位")
    print("\n接着跑：check 竞品信息示例.xlsx　和　compare 竞品信息示例.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读 .xlsx 竞品表、能写对比 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写调研报告 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("认列：竞品名 / 价格 / 核心功能 / 目标客户 / 渠道 / 月活销量 / 评分 / 优点 / 缺点 / 备注")
    print("输入支持 .xlsx 和 .csv；全部本机运行：不联网、不用 Key、不调模型、不上传数据。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="cr.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("compare", help="主命令：出功能矩阵、定位、差距、机会，存 Excel 和 Word")
    c.add_argument("file", help="竞品信息表（.xlsx 或 .csv）")
    c.add_argument("--ours", help="哪一行是我方（写名字，表里备注写「我方」也可以）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")

    c = s.add_parser("check", help="分级检查表里的数据；不带文件就用算例自检引擎")
    c.add_argument("file", nargs="?", help="竞品信息表（.xlsx 或 .csv）")
    c.add_argument("--ours", help="哪一行是我方")

    c = s.add_parser("sample", help="造一份 7 家竞品的示例表（故意留 3 处问题）")
    c.add_argument("--out", help="示例表存到哪（默认当前目录）")

    return hk.run(p, {"compare": cmd_compare, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
