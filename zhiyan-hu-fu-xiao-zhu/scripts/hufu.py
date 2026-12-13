"""护肤流程自查：读产品清单（产品、类型、主要成分、使用时段、频率、适用肤质），
按内置步骤顺序（洁面 1 → 水 2 → 精华 3 → 乳霜 4 → 防晒 5，去角质、面膜按 1.5、3.5 插进去）给产品排位，
顺序倒挂标出来；按成分规则查酸类与视黄醇同用、酸类叠加超过 2 种、高浓度维 C 与烟酰胺同用、
酒精配敏感肌、去角质与 A 醇同晚；查防晒缺失、频率过高、早间用光敏成分。
出流程表、冲突清单、建议三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from decimal import Decimal
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("护肤流程自查只看产品清单里的成分、时段和频率，不是医疗或皮肤科诊断意见；"
            "皮肤已经出问题（红肿、刺痛、爆痘不退）请停用可疑产品并就医。")

# ---------- 步骤、类型 ----------

STEP_ORDER = [(Decimal("1"), "洁面"), (Decimal("1.5"), "去角质"), (Decimal("2"), "水"),
              (Decimal("3"), "精华"), (Decimal("3.5"), "面膜"), (Decimal("4"), "乳霜"),
              (Decimal("5"), "防晒")]
STEP = {k: v for v, k in STEP_ORDER}
STEP_LABEL = {k: f"{float(k):g} {v}" for k, v in STEP_ORDER}
STEP_LABEL[Decimal("1.5")] = "1.5 去角质（洁面后、水之前）"
STEP_LABEL[Decimal("3.5")] = "3.5 面膜（精华后、乳霜前）"

TYPES = ("洁面", "水", "精华", "乳霜", "防晒", "去角质", "面膜")
TYPE_ALIASES = {
    "洁面": ("洁面", "洗面奶", "洁面乳", "洗颜", "清洁", "洁颜", "洗面"),
    "水": ("水", "爽肤水", "化妆水", "调理水", "柔肤水", "精粹水", "喷雾"),
    "精华": ("精华", "精华液", "原液", "安瓶", "精粹"),
    "乳霜": ("乳霜", "乳液", "面霜", "保湿乳", "保湿霜", "润肤乳", "啫喱", "凝霜", "凝露"),
    "防晒": ("防晒", "防晒霜", "防晒乳", "隔离", "防晒喷雾", "遮阳"),
    "去角质": ("去角质", "磨砂", "去死皮", "清洁泥膜", "酸类棉片"),
    "面膜": ("面膜", "睡眠面膜", "片状面膜", "涂抹面膜", "泥膜"),
}
TIME_ALIASES = (
    (("早", "晚"), ("早晚", "早+晚", "早/晚", "早和晚", "早晚各一次", "早晚各")),
    (("早",), ("早", "早间", "早上", "早晨", "上午", "白天", "日间", "am")),
    (("晚",), ("晚", "晚间", "晚上", "夜晚", "夜间", "睡前", "pm")),
)
SKIN_MAP = {
    "干": "干", "干皮": "干", "干性": "干", "干性肌": "干", "干性皮肤": "干", "缺水": "干",
    "油": "油", "油皮": "油", "油性": "油", "油性肌": "油", "油性皮肤": "油", "痘痘肌": "油",
    "混合": "混合", "混合皮": "混合", "混油": "混合", "混干": "混合", "混合性": "混合",
    "敏感": "敏感", "敏感肌": "敏感", "敏感皮": "敏感", "敏感性": "敏感", "敏感皮肤": "敏感",
    "不限": "不限", "所有肤质": "不限", "任意": "不限", "通用": "不限", "全肤质": "不限",
}

# ---------- 成分 ----------

ACID_ALIASES = {
    "水杨酸": "水杨酸", "bha": "水杨酸",
    "果酸": "果酸", "aha": "果酸", "甘醇酸": "果酸", "乙醇酸": "果酸", "乳酸": "果酸",
    "杏仁酸": "杏仁酸",
}
RETINOL_ALIASES = ("视黄醇", "a醇", "维a醇", "视黄醛", "维生素a", "维他命a", "retinol")
VC_ALIASES = ("维生素c", "维c", "vc", "抗坏血酸", "左旋c")
NIA_ALIASES = ("烟酰胺", "维生素b3", "维b3")
ALCOHOL_ALIASES = ("酒精", "乙醇", "变性乙醇", "alcohol")

VC_HIGH = Decimal("10")     # 高浓度 VC：> 10%
NIA_HIGH = Decimal("5")     # 烟酰胺：> 5%

# ---------- 表头 ----------

PROD_ALIASES = {
    "name": ("产品", "产品名称", "品名", "名称", "产品名", "单品"),
    "type": ("类型", "产品类型", "品类", "类别", "产品分类"),
    "ing": ("主要成分", "成分", "核心成分", "关键成分", "成分表", "有效成分"),
    "time": ("使用时段", "时段", "早晚", "使用时间", "使用时段（早/晚）", "时间"),
    "freq": ("频率", "使用频率", "频次", "使用频次", "使用次数"),
    "skin": ("适用肤质", "肤质", "适合肤质", "肤质类型", "适用皮肤"),
}
PROD_ORDER = ["name", "type", "ing", "time", "freq", "skin"]
PROD_NAME = {"name": "产品", "type": "类型", "ing": "主要成分", "time": "使用时段",
             "freq": "频率", "skin": "适用肤质"}
PROD_NEED = ("name", "type", "ing", "time")


# ---------- 读表 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, aliases, order):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in order:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in aliases[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(order):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            hit = [a for a in aliases[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def score_prod(cols):
    if not all(k in cols for k in PROD_NEED):
        return -1
    return len(cols) + (1 if "freq" in cols else 0) + (1 if "skin" in cols else 0)


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, PROD_ALIASES, PROD_ORDER)
        sc = score_prod(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        import csv
        import io
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [("CSV", [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)])]
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        if sheet:
            if sheet not in wb.sheetnames:
                raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(wb.sheetnames)}")
            names = [sheet]
        else:
            names = list(wb.sheetnames)
        out = []
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                out.append((name, rows[:20000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


# ---------- 解析 ----------

def parse_type(v):
    t = norm(v)
    if not t:
        return None
    for k, al in TYPE_ALIASES.items():
        if t in [norm(a) for a in al]:
            return k
    best = None
    for k, al in TYPE_ALIASES.items():
        for a in al:
            if norm(a) and norm(a) in t:
                if best is None or len(norm(a)) > len(best[1]):
                    best = (k, norm(a))
    return None if best is None else best[0]


def parse_times(v):
    t = norm(v)
    if not t:
        return None
    for al in TIME_ALIASES[0][1]:
        if norm(al) in t:
            return {"早", "晚"}
    if "早" in t and "晚" in t:
        return {"早", "晚"}
    for al in TIME_ALIASES[1][1]:
        if norm(al) in t:
            return {"早"}
    for al in TIME_ALIASES[2][1]:
        if norm(al) in t:
            return {"晚"}
    return None


CN_NUM = {"一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7}


def parse_freq(v):
    """返回每周次数（Decimal）；认不出返回 None。"""
    t = norm(v)
    if not t:
        return None
    if re.search(r"每天|每日|天天|一日一次|一天一次|每天一次", t):
        return Decimal(7)
    if re.search(r"隔天|隔日|每两?天|两天一次|间隔一天|间日", t):
        return Decimal("3.5")
    m = re.search(r"(?:每周|一周|每星期|每礼拜)\s*(\d)\s*次", t)
    if not m:
        m = re.search(r"(\d)\s*次\s*/?\s*(?:周|星期|礼拜)", t)
    if m:
        n = int(m.group(1))
        return Decimal(n) if 1 <= n <= 7 else None
    m = re.search(r"(?:每|一)\s*(周|星期|礼拜)\s*(一|二|两|三|四|五|六|七)\s*次?", t)
    if m:
        return Decimal(CN_NUM[m.group(2)])
    m = re.search(r"(?:每|一)\s*(周|星期|礼拜)\s*(\d)\s*次?", t)
    if m:
        n = int(m.group(2))
        return Decimal(n) if 1 <= n <= 7 else None
    if re.search(r"每(周|星期|礼拜)", t):
        return Decimal(1)
    return None


def parse_skin(v):
    """返回 (集合, 认不出的写法)；不限 单独处理。"""
    raw = str(v or "").strip()
    if not raw:
        return None, raw
    parts = [p for p in re.split(r"[、,，/；;＋+&\s]+", raw) if p]
    out, bad = set(), []
    for p in parts:
        k = SKIN_MAP.get(norm(p))
        if k is None:
            bad.append(p)
        else:
            out.add(k)
    if bad:
        return None, "、".join(bad)
    return out or None, raw


def scan_ing(ing):
    low = str(ing or "").lower().replace(" ", "")
    acids = {v for k, v in ACID_ALIASES.items() if k in low}
    has_retinol = any(a in low for a in RETINOL_ALIASES)
    has_vc = any(a in low for a in VC_ALIASES)
    has_nia = any(a in low for a in NIA_ALIASES)
    has_alcohol = any(a in low for a in ALCOHOL_ALIASES)
    return {
        "acids": acids, "retinol": has_retinol, "vc": has_vc, "nia": has_nia,
        "alcohol": has_alcohol,
        "vc_conc": conc_of(low, VC_ALIASES), "nia_conc": conc_of(low, NIA_ALIASES),
    }


def conc_of(low, aliases):
    for a in sorted(aliases, key=len, reverse=True):
        m = re.search(re.escape(a) + r"[^0-9%]{0,10}(\d+(?:\.\d+)?)\s*%", low)
        if m:
            return Decimal(m.group(1))
        m = re.search(r"(\d+(?:\.\d+)?)\s*%\s*[^0-9]{0,4}?" + re.escape(a), low)
        if m:
            return Decimal(m.group(1))
    return None


def parse_products(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        name = str(g("name") or "").strip()
        if name.startswith(("合计", "小计", "总计", "说明", "备注")):
            continue
        ing = str(g("ing") or "").strip()
        skin, skin_bad = parse_skin(g("skin"))
        p = {
            "row": i + 1,
            "name": name,
            "type": parse_type(g("type")),
            "type_raw": str(g("type") or "").strip(),
            "ing": ing,
            "time": parse_times(g("time")),
            "time_raw": str(g("time") or "").strip(),
            "freq": parse_freq(g("freq")),
            "freq_raw": str(g("freq") or "").strip(),
            "skin": skin,
            "skin_raw": str(g("skin") or "").strip(),
            "skin_bad": skin_bad,
        }
        p.update(scan_ing(ing))
        p["step"] = STEP.get(p["type"]) if p["type"] else None
        p["status"] = []
        out.append(p)
    return out


def q(x, n="0.1"):
    from decimal import ROUND_HALF_UP
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(Decimal(n), rounding=ROUND_HALF_UP)


def fmt_n(x):
    return "" if x is None else f"{float(x):g}"


# ---------- 计算 ----------

def analyze(prods):
    probs = []

    def add(lv, who, row, what, why, fix):
        probs.append({"lv": lv, "who": who or "产品", "row": row, "what": what,
                      "why": why, "fix": fix})

    seen = {}
    for p in prods:
        nm = p["name"] or "（没写产品名）"
        key = norm(p["name"])
        if not p["name"]:
            p["status"].append("缺产品名")
            add("✘", nm, p["row"], "缺产品名", "流程表按产品名列，没名字没法排",
                "补上产品名（品牌 + 品名，比如「某牌 氨基酸洁面」）")
        elif key in seen:
            p["status"].append("重名")
            add("⚠", nm, p["row"],
                f"产品重名：和第 {seen[key]['row']} 行同名",
                "同一个产品登记了两次，成分会被算两遍，冲突也可能重复报",
                "同一条产品只留一行；分装、替换装用不同名字，比如加个小瓶")
        else:
            seen[key] = p

        if p["type"] is None:
            p["status"].append("类型认不出")
            add("✘", nm, p["row"],
                f"类型认不出：{p['type_raw'] or '（空）'}",
                "排位靠类型定步骤，认不出就排不进流程",
                "只能填 洁面 / 水 / 精华 / 乳霜 / 防晒 / 去角质 / 面膜；"
                "洗面奶、面霜、爽肤水这种写法也认")
        if p["time"] is None:
            p["status"].append("时段认不出")
            add("✘", nm, p["row"],
                f"使用时段认不出：{p['time_raw'] or '（空）'}",
                "流程按早、晚分开排，认不出时段就排不进去",
                "填 早 / 晚 / 早晚（早间、睡前、早上晚上这种写法也认）")
        if not p["ing"]:
            p["status"].append("缺成分")
            add("⚠", nm, p["row"], "主要成分为空",
                "成分冲突全靠这一列，空着只能查顺序，查不了叠加",
                "照产品成分表把主要活性成分抄进来（水杨酸 2%、视黄醇 0.3% 这种连浓度一起写）")
        if p["freq"] is None:
            p["status"].append("频率认不出")
            add("✘", nm, p["row"],
                f"频率认不出：{p['freq_raw'] or '（空）'}",
                "频率过高、间隔重复都靠这一列判断",
                "填 每天 / 隔天 / 每周 N 次（一周三次、3 次/周 也认）")
        if p["skin"] is None:
            p["status"].append("肤质认不出")
            add("✘", nm, p["row"],
                f"适用肤质认不出：{p['skin_bad'] or p['skin_raw'] or '（空）'}",
                "酒精配敏感肌、A 醇配敏感肌这两条要靠它判断",
                "填 干 / 油 / 混合 / 敏感 / 不限，可以多选（干、敏感）")

    named = [p for p in prods if p["name"]]

    def has_time(p, t):
        return bool(p["time"]) and t in p["time"]

    def names(ps):
        return "、".join(dict.fromkeys(p["name"] for p in ps))

    # 1. 顺序倒挂：同一时段里，表里的先后和内置步骤顺序不一致
    for t in ("早", "晚"):
        seq = [p for p in prods if has_time(p, t) and p["step"] is not None and p["name"]]
        mx, prev = None, None
        for p in seq:
            if mx is not None and p["step"] < mx:
                p["status"].append("顺序倒挂")
                add("⚠", p["name"], p["row"],
                    f"{t}间顺序倒挂：「{p['name']}」（{STEP_LABEL[p['step']]}）"
                    f"排在「{prev['name']}」（{STEP_LABEL[prev['step']]}）后面",
                    "表里的先后就是护肤的先后；步骤倒过来用，前一步的产品会把后一步挡住",
                    f"把「{p['name']}」挪到「{STEP_LABEL[p['step']]}」那一档，"
                    f"「{prev['name']}」留在「{STEP_LABEL[prev['step']]}」")
            if mx is None or p["step"] > mx:
                mx, prev = p["step"], p

    retinol_ps = [p for p in named if p["retinol"]]
    acid_ps = [p for p in named if p["acids"]]

    # 2. 酸类与视黄醇同用
    for t in ("早", "晚"):
        a = [p for p in acid_ps if has_time(p, t)]
        r = [p for p in retinol_ps if has_time(p, t)]
        if a and r:
            for p in a + r:
                if "成分冲突" not in p["status"]:
                    p["status"].append("成分冲突")
            add("✘", names(a + r), None,
                f"{t}间酸类和视黄醇（A 醇）一起用：{names(a)} + {names(r)}",
                "酸会加快角质代谢，视黄醇也在加速代谢，两者同一时段叠加，"
                "刺痛、脱皮、泛红的风险明显变高",
                "分开：酸类放晚上、视黄醇换成隔天或先停一两周；实在要一起用，"
                "至少隔 30 分钟，并且从低浓度低频开始")

    # 3. 酸类叠加超过 2 种
    all_acids = set()
    for p in acid_ps:
        all_acids |= p["acids"]
    if len(all_acids) > 2:
        for p in acid_ps:
            if "成分冲突" not in p["status"]:
                p["status"].append("成分冲突")
        add("✘", names(acid_ps), None,
            "酸类叠加超过 2 种：" + "、".join(sorted(all_acids)),
            "不同酸的作用层次不一样，一起上等于把去角质强度翻倍，"
            "屏障受损比效果来得快",
            "留一种主酸，其他停掉或换成不同天用；一周刷酸总次数不超过 2～3 次")

    # 4. 高浓度 VC 与烟酰胺同用
    for t in ("早", "晚"):
        vc = [p for p in named if p["vc"] and has_time(p, t)
              and p["vc_conc"] is not None and p["vc_conc"] > VC_HIGH]
        nia = [p for p in named if p["nia"] and has_time(p, t)
               and p["nia_conc"] is not None and p["nia_conc"] > NIA_HIGH]
        if vc and nia:
            for p in vc + nia:
                if "成分冲突" not in p["status"]:
                    p["status"].append("成分冲突")
            add("✘", names(vc + nia), None,
                f"{t}间高浓度维 C（> {fmt_n(VC_HIGH)}%）和烟酰胺（> {fmt_n(NIA_HIGH)}%）一起用："
                f"{names(vc)} + {names(nia)}",
                "高浓度维 C 的酸性环境会让烟酰胺水解出烟酸，脸容易发红发热，"
                "两边都白搭",
                "一个放早一个放晚（维 C 早上、烟酰胺晚上），或者中间隔 20 分钟以上")

    vc_unknown = [p for p in named if p["vc"] and p["vc_conc"] is None]
    for p in vc_unknown:
        add("·", p["name"], p["row"], "写了维 C 但没写浓度",
            "浓度决定能不能和烟酰胺同用（> 10% 就要分开）",
            "成分表里补上浓度，比如「维生素C 15%」；没写就按 10% 以下算，别和烟酰胺同一步用")

    # 5. 酒精配敏感肌
    for p in named:
        if p["alcohol"] and p["skin"] and "敏感" in p["skin"]:
            p["status"].append("酒精配敏感肌")
            add("⚠", p["name"], p["row"], f"「{p['name']}」含酒精，适用肤质写了敏感",
                "酒精挥发快、溶脂强，敏感肌用着当时凉，久了屏障更薄",
                "敏感肌换成无酒精的爽肤水；已经买了的可以稀释或只在局部用，别湿敷")

    # 6. 去角质与 A 醇同晚
    exf = [p for p in named if p["type"] == "去角质" and has_time(p, "晚")]
    ret_night = [p for p in retinol_ps if has_time(p, "晚")]
    if exf and ret_night:
        for p in exf + ret_night:
            if "成分冲突" not in p["status"]:
                p["status"].append("成分冲突")
        add("✘", names(exf + ret_night), None,
            f"去角质和 A 醇同一晚用：{names(exf)} + {names(ret_night)}",
            "去角质已经把老废角质剥了一层，当晚再用视黄醇，等于在没保护的脸上加刺激",
            "错开：去角质那晚只用保湿和修护，A 醇挪到另一天；两边都从低频率开始")

    # 7. 防晒缺失
    morning = [p for p in named if has_time(p, "早") and p["type"]]
    if not morning:
        add("⚠", "整个流程", None, "没有早间产品",
            "早间流程缺了，防晒、保湿都排不上",
            "至少加两样：温和洁面（或清水）+ 防晒")
    elif not any(p["type"] == "防晒" for p in morning):
        add("⚠", "整个流程", None, "早间没有防晒",
            "不防晒，前面淡斑、抗老、刷酸的效果都会被紫外线抵消",
            "早间最后一步加防晒（SPF30、PA+++ 以上）；阴天、室内靠窗也要用")
    for p in named:
        if p["type"] == "防晒" and has_time(p, "晚"):
            p["status"].append("防晒排晚间")
            add("·", p["name"], p["row"], "防晒排在晚间",
                "防晒是早间最后一步，晚上用没有意义，还可能闷痘",
                "把时段改成早")

    # 8. 频率过高
    for p in named:
        if p["type"] == "去角质" and p["freq"] is not None and p["freq"] > 2:
            p["status"].append("频率过高")
            add("⚠", p["name"], p["row"],
                f"去角质每周 {fmt_n(p['freq'])} 次，超过 2 次/周",
                "去角质太勤，角质层来不及长回来，后面用什么都刺痛",
                "降到每周 1～2 次；干皮、敏感肌两周 1 次就够")
    for p in retinol_ps:
        if p["freq"] is not None and p["freq"] >= 7:
            if p["skin"] and "敏感" in p["skin"]:
                p["status"].append("频率过高")
                add("⚠", p["name"], p["row"],
                    f"「{p['name']}」每天用，而且适用肤质是敏感",
                    "视黄醇每天上、又是敏感肌，最常见的结果是脱皮、泛红、爆小痘",
                    "改成隔天或每周 2～3 次，先用保湿打底，适应了再加频率")
            else:
                add("·", p["name"], p["row"], f"「{p['name']}」每天用",
                    "视黄醇天天用，耐受没建立起来容易刺激",
                    "头两周隔天用，没刺痛再每天用；用完第二天一定防晒")

    # 9. 早间用光敏成分
    for p in named:
        if not has_time(p, "早"):
            continue
        if p["retinol"] or p["acids"]:
            what = "视黄醇（A 醇）" if p["retinol"] else "酸类"
            p["status"].append("早间光敏")
            add("✘", p["name"], p["row"], f"早间用光敏成分：{what}（{p['name']}）",
                "视黄醇和酸类会让角质变薄、对紫外线更敏感，白天用等于给太阳递刀子",
                "挪到晚间；白天用的话必须叠足防晒，最好干脆改到晚上")

    # 10. 顺序小结 + 统计
    for p in prods:
        if not p["status"]:
            p["status"].append("正常")

    order = {"✘": 0, "⚠": 1, "·": 2}
    probs.sort(key=lambda x: (order[x["lv"]], x["row"] or 0))

    by_time = {"早": [], "晚": []}
    for t in ("早", "晚"):
        ps = [p for p in prods if has_time(p, t) and p["step"] is not None]
        ps.sort(key=lambda p: (p["step"], p["row"]))
        by_time[t] = ps

    return {"rows": prods, "problems": probs, "by_time": by_time,
            "acids": sorted(all_acids), "retinol": retinol_ps, "acid_ps": acid_ps}


def routine_for(skin):
    R = {
        "干": ("温水或温和洁面 → 保湿水 → 保湿乳 → 防晒",
              "温和洁面 → 保湿精华 → 面霜（冬天可加一缕面油）",
              "少用皂基洁面；水别太烫；空调房备一支保湿喷雾，喷完记得补乳"),
        "油": ("温和洁面（氨基酸类）→ 清爽水 → 啫喱乳 → 清爽型防晒",
              "洁面 → 水杨酸（每周 2 次）→ 轻薄乳霜",
              "别天天磨砂；出油多也要保湿；防晒选不泛油、不搓泥的"),
        "混合": ("温和洁面（T 区多揉两下）→ 水 → 乳液 → 防晒",
               "洁面 → 精华（T 区控油、U 区保湿）→ 面霜（U 区厚一点）",
               "分区护理最省事；T 区可以单用含水杨酸的化妆水，U 区别刷酸"),
        "敏感": ("清水或极温和洁面 → 舒缓水（可省）→ 修护乳霜 → 物理防晒",
               "温和洁面 → 修护精华 → 修护霜",
               "不加酸、不加 A 醇、避开酒精香精；一次只加一个新东西"),
    }
    return R[skin]


# ---------- 打印 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    gap = max(0, n - dw(s))
    return " " * gap + s if right else s + " " * gap


def print_table(head, rows):
    widths = [dw(h) for h in head]
    for r in rows:
        for i, v in enumerate(r):
            widths[i] = max(widths[i], dw(v))
    print("  " + "  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  " + "  ".join("-" * widths[i] for i in range(len(head))))
    for r in rows:
        print("  " + "  ".join(pad(v, widths[i]) for i, v in enumerate(r)))


# ---------- Excel ----------

def _style(ws, row, head, head_fill, box, center, bold=True):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=bold)
        c.fill = head_fill
        c.alignment = center
        c.border = box


def build_flow(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "流程表"
    ws.append(["护肤流程（按内置步骤排位；早、晚各一列，从上往下就是使用顺序）"])
    ws["A1"].font = Font(bold=True, size=11)
    _style(ws, 2, ["步骤", "早间", "晚间"], head_fill, box, center)
    for i, (step, label) in enumerate(STEP_ORDER, 3):
        early = [p["name"] for p in res["by_time"]["早"] if p["step"] == step]
        night = [p["name"] for p in res["by_time"]["晚"] if p["step"] == step]
        ws.cell(i, 1, STEP_LABEL[step]).border = box
        c1 = ws.cell(i, 2, "、".join(early) or "—")
        c2 = ws.cell(i, 3, "、".join(night) or "—")
        for c in (c1, c2):
            c.border = box
            c.alignment = Alignment(vertical="top", wrap_text=True)
        if not early:
            c1.fill = PatternFill("solid", fgColor="F2F2F2")
        if not night:
            c2.fill = PatternFill("solid", fgColor="F2F2F2")
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 42
    ws.column_dimensions["C"].width = 42

    ws2 = wb.create_sheet("明细")
    head2 = ["序号", "产品", "类型", "步骤", "时段", "频率", "每周次数", "主要成分",
             "适用肤质", "状态"]
    _style(ws2, 1, head2, head_fill, box, center)
    for i, p in enumerate(res["rows"], 2):
        row = [i - 1, p["name"], p["type"] or p["type_raw"], STEP_LABEL.get(p["step"], "未排位"),
               p["time_raw"] or "—", p["freq_raw"] or "—", fmt_n(p["freq"]),
               p["ing"] or "（空）", p["skin_raw"] or "—", "、".join(p["status"])]
        for j, val in enumerate(row, 1):
            c = ws2.cell(i, j, val)
            c.border = box
            c.alignment = Alignment(vertical="top", wrap_text=True)
        if p["step"] is None:
            for j in range(1, len(head2) + 1):
                ws2.cell(i, j).fill = red
        elif p["status"] != ["正常"]:
            for j in range(1, len(head2) + 1):
                ws2.cell(i, j).fill = yellow
        else:
            ws2.cell(i, len(head2)).fill = green
    for j, w in enumerate([6, 22, 9, 22, 11, 11, 9, 34, 11, 24], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("口径说明")
    ws3["A1"] = "流程表怎么排的"
    ws3["A1"].font = Font(bold=True, size=12)
    notes = [
        ("步骤顺序", "洁面 1 → 水 2 → 精华 3 → 乳霜 4 → 防晒 5；去角质在洁面后、水之前（1.5），"
                     "面膜在精华后、乳霜前（3.5）"),
        ("早 / 晚", "按「使用时段」分两列；写「早晚」的产品两列都出现"),
        ("顺序倒挂", "表里的先后和步骤顺序不一致时标出来：比如乳霜排在了精华前面"),
        ("频率", "去角质每周超过 2 次、A 醇每天用（尤其敏感肌）会提醒"),
        ("光敏成分", "视黄醇（A 醇）、水杨酸、果酸、杏仁酸建议只在晚间用；白天用必须叠足防晒"),
        ("口径", f"数据来源：{meta['note']}；只按清单里写的内容判断，没写浓度的按没写处理"),
        ("声明", "不是医疗或皮肤科诊断意见；皮肤有红肿、刺痛、脱皮，先停用可疑产品并就医"),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws3.cell(i, 1, k).font = Font(bold=True)
        ws3.cell(i, 2, v)
        ws3.cell(i, 1).border = box
        ws3.cell(i, 2).border = box
        ws3.cell(i, 2).alignment = Alignment(vertical="top", wrap_text=True)
    ws3.column_dimensions["A"].width = 12
    ws3.column_dimensions["B"].width = 84

    wb.save(str(out))
    return len(res["rows"])


def build_conflicts(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "冲突清单"
    head = ["级别", "行号", "涉及产品", "问题", "为什么", "怎么改"]
    _style(ws, 1, head, head_fill, box, center)
    for i, p in enumerate(res["problems"], 2):
        row = [p["lv"], p["row"] or "", p["who"], p["what"], p["why"], p["fix"]]
        for j, val in enumerate(row, 1):
            c = ws.cell(i, j, val)
            c.border = box
            c.alignment = Alignment(vertical="top", wrap_text=True)
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        if fill:
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = fill
    if not res["problems"]:
        ws.cell(2, 1, "没发现问题：顺序、成分、频率、防晒都对得上。")
    for j, w in enumerate([6, 7, 26, 40, 44, 46], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("统计")
    head2 = ["级别", "条数", "说明"]
    _style(ws2, 1, head2, head_fill, box, center)
    desc = {"✘": "必须改：要么刺激风险高，要么流程根本排不对",
            "⚠": "留意：现在用着没问题，但这么排迟早出问题",
            "·": "看一眼：不影响判断，但补上更好"}
    for i, lv in enumerate(("✘", "⚠", "·"), 2):
        n = sum(1 for p in res["problems"] if p["lv"] == lv)
        ws2.cell(i, 1, lv).border = box
        ws2.cell(i, 2, n).border = box
        ws2.cell(i, 3, desc[lv]).border = box
    ws2.cell(5, 1, "合计").font = Font(bold=True)
    ws2.cell(5, 2, len(res["problems"])).font = Font(bold=True)
    ws2.cell(5, 3, "行号是原表里的行号，从 1 数").font = Font(bold=True)
    ws2.column_dimensions["A"].width = 8
    ws2.column_dimensions["B"].width = 8
    ws2.column_dimensions["C"].width = 48

    ws3 = wb.create_sheet("查了哪些")
    _style(ws3, 1, ["规则", "这次查到的情况", "说明"], head_fill, box, center)
    rows = [
        ("顺序倒挂", str(sum(1 for p in res["problems"] if "顺序倒挂" in p["what"])),
         "同一时段的产品先后和 洁面→水→精华→乳霜→防晒 不一致"),
        ("酸 + A 醇", str(sum(1 for p in res["problems"] if "酸类和视黄醇" in p["what"])),
         "同一时段里既有酸类又有视黄醇（A 醇）"),
        ("酸类叠加", f"{len(res['acids'])} 种：" + ("、".join(res["acids"]) or "—"),
         "超过 2 种酸同时上，去角质强度翻倍"),
        ("维 C + 烟酰胺", str(sum(1 for p in res["problems"] if "维 C" in p["what"] and "烟酰胺" in p["what"])),
         "维 C > 10% 且烟酰胺 > 5%，同一时段用"),
        ("酒精 + 敏感肌", str(sum(1 for p in res["problems"] if "含酒精" in p["what"])),
         "含酒精的产品标了敏感肌适用"),
        ("去角质 + A 醇", str(sum(1 for p in res["problems"] if "同一晚" in p["what"])),
         "同一晚既去角质又用 A 醇"),
        ("防晒缺失", str(sum(1 for p in res["problems"] if "没有防晒" in p["what"] or "没有早间产品" in p["what"])),
         "早间没有防晒类型的产品"),
        ("频率过高", str(sum(1 for p in res["problems"] if "超过 2 次/周" in p["what"] or "每天用，而且" in p["what"])),
         "去角质 > 2 次/周、A 醇每天用且敏感肌"),
        ("早间光敏", str(sum(1 for p in res["problems"] if "早间用光敏" in p["what"])),
         "早间用了视黄醇或酸类"),
    ]
    for i, (k, v, note) in enumerate(rows, 2):
        ws3.cell(i, 1, k).border = box
        c = ws3.cell(i, 2, v)
        c.border = box
        c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        ws3.cell(i, 3, note).border = box
        ws3.cell(i, 3).alignment = Alignment(vertical="top", wrap_text=True)
    ws3.column_dimensions["A"].width = 16
    ws3.column_dimensions["B"].width = 22
    ws3.column_dimensions["C"].width = 56

    wb.save(str(out))
    return len(res["problems"])


def build_advice(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "按肤质"
    ws.append(["各肤质的最小流程：能坚持下来的才叫流程；先做减法，再加单品"])
    ws["A1"].font = Font(bold=True, size=11)
    _style(ws, 2, ["肤质", "早间", "晚间", "注意"], head_fill, box, center)
    for i, skin in enumerate(("干", "油", "混合", "敏感"), 3):
        am, pm, note = routine_for(skin)
        ws.cell(i, 1, skin).border = box
        for j, v in ((2, am), (3, pm), (4, note)):
            c = ws.cell(i, j, v)
            c.border = box
            c.alignment = Alignment(vertical="top", wrap_text=True)
    for j, w in enumerate([8, 40, 42, 46], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("针对你的清单")
    ws2.append(["按你这份产品清单查出来的问题，先改 ✘ 再改 ⚠"])
    ws2["A1"].font = Font(bold=True, size=11)
    _style(ws2, 2, ["级别", "涉及产品", "问题", "建议"], head_fill, box, center)
    i = 3
    for p in res["problems"]:
        if p["lv"] == "·":
            continue
        ws2.cell(i, 1, p["lv"]).border = box
        ws2.cell(i, 2, p["who"]).border = box
        ws2.cell(i, 3, p["what"]).border = box
        ws2.cell(i, 4, p["fix"]).border = box
        for j in range(1, 5):
            ws2.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
        i += 1
    if i == 3:
        ws2.cell(3, 1, "没发现问题，按现在的流程用就行。")
    for j, w in enumerate([6, 26, 42, 52], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("通用")
    ws3["A1"] = "不管什么肤质都用得上的几条"
    ws3["A1"].font = Font(bold=True, size=12)
    tips = [
        ("先试用", "新产品先在耳后或下颌角涂 3 天，没红没痒再上脸"),
        ("一次加一个", "两周内只加一个新东西，出问题才知道是谁的锅"),
        ("从低频起步", "刷酸、A 醇都从每周 1～2 次开始，适应了再加"),
        ("防晒每天", "阴天、室内靠窗也要用；用量一枚硬币大小，出门前 15 分钟涂"),
        ("保湿打底", "用 A 醇、酸类之前先涂一层保湿，刺激会小很多"),
        ("别叠太多", "同一步最多一样，活性成分一天别超过两种"),
        ("看待产品", "成分表靠前的才是主要的，排在香精后面的基本是陪跑"),
        ("记录反应", "换了产品记一笔日期和反应，出问题能倒查"),
        ("保存", "避光、避热，开封后按瓶身标注的月数用完"),
        ("就医", "红肿、刺痛、爆痘两周不退，停用所有活性成分并看皮肤科"),
    ]
    for i, (k, v) in enumerate(tips, 3):
        ws3.cell(i, 1, k).font = Font(bold=True)
        ws3.cell(i, 2, v)
        ws3.cell(i, 1).border = box
        ws3.cell(i, 2).border = box
        ws3.cell(i, 2).alignment = Alignment(vertical="top", wrap_text=True)
    ws3.cell(len(tips) + 5, 1, "以上只是护肤流程的整理建议，不是医疗或皮肤科诊断意见；"
                               "皮肤问题请就医。").font = Font(bold=True)
    ws3.column_dimensions["A"].width = 12
    ws3.column_dimensions["B"].width = 88

    wb.save(str(out))
    return len(res["problems"])


# ---------- 命令 ----------

def load_book(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, a.sheet)
    if a.sheet:
        name, rows = sheets[0]
        hrow, cols, sc = find_header(rows)
        if hrow is None:
            raise hk.UserError(f"「{name}」里没找到产品表头：需要「产品」「类型」「主要成分」"
                               "「使用时段」；表头放在前几行，别合并单元格")
        return f, name, rows, hrow, cols
    best = (-1, None, None, None)
    for nm, rows in sheets:
        hrow, cols, sc = find_header(rows)
        if sc > best[0]:
            best = (sc, nm, rows, (hrow, cols))
    if best[0] < 0:
        raise hk.UserError("没找到产品清单：工作表里要有「产品」「类型」「主要成分」「使用时段」这几列")
    return f, best[1], best[2], best[3][0], best[3][1]


def run_all(a, quiet_note=False):
    f, sheet, rows, hrow, cols = load_book(a)
    prods = parse_products(rows, hrow, cols)
    if not prods:
        raise hk.UserError(f"「{sheet}」里只有表头，没有产品；先跑 sample 看看表该怎么填")
    res = analyze(prods)

    out_dir = Path(a.out_dir).expanduser() if getattr(a, "out_dir", None) else Path.cwd()
    xls1 = hk.new_path(out_dir / "流程表.xlsx")
    xls2 = hk.new_path(out_dir / "冲突清单.xlsx")
    xls3 = hk.new_path(out_dir / "建议.xlsx")
    meta = {"note": f"数据来源：{f.name}（工作表「{sheet}」）"}
    build_flow(xls1, res, meta)
    build_conflicts(xls2, res, meta)
    build_advice(xls3, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」），认出 {len(cols)} 列："
          + "、".join(PROD_NAME[r] for r in PROD_ORDER if r in cols))
    print("\n一、产品排位（从上往下就是使用顺序）")
    rows_out = []
    for step, label in STEP_ORDER:
        early = "、".join(p["name"] for p in res["by_time"]["早"] if p["step"] == step) or "—"
        night = "、".join(p["name"] for p in res["by_time"]["晚"] if p["step"] == step) or "—"
        rows_out.append([STEP_LABEL[step], early, night])
    print_table(["步骤", "早间", "晚间"], rows_out)
    unp = [p for p in res["rows"] if p["step"] is None]
    if unp:
        print(f"  未排位 {len(unp)} 个：" + "、".join(p["name"] or f"第 {p['row']} 行" for p in unp))

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n二、成分与流程检查：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"][:12]:
        where = f"第 {p['row']} 行" if p["row"] else "整体"
        print(f"  {p['lv']} {where}　{p['what']}")
    if len(res["problems"]) > 12:
        print(f"  （还有 {len(res['problems']) - 12} 条，见「冲突清单.xlsx」）")
    if not res["problems"]:
        print("  没发现问题。")

    skins = set()
    for p in res["rows"]:
        if p["skin"]:
            skins |= (p["skin"] - {"不限"})
    print("\n三、按肤质的简化流程")
    for skin in [s for s in ("干", "油", "混合", "敏感") if s in skins] or ["干", "油", "混合", "敏感"]:
        am, pm, note = routine_for(skin)
        print(f"  {skin}：早 {am}")
        print(f"      晚 {pm}")
    print("\n已生成：")
    print(f"  {xls1}")
    print("    流程表（早 / 晚两列按步骤排位）+ 明细 + 口径说明")
    print(f"  {xls2}")
    print("    冲突清单（✘ 必须改、⚠ 留意、· 看一眼）+ 统计 + 查了哪些")
    print(f"  {xls3}")
    print("    按肤质 + 针对你的清单 + 通用")
    print("\n以上只是流程整理，不是医疗或皮肤科诊断意见；皮肤问题请就医。")
    if not quiet_note:
        print("改过清单之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_report(a):
    return run_all(a)


def cmd_check(a):
    if not getattr(a, "file", None):
        return builtin_check()
    print("体检模式：读表、排位、查冲突，并出三份表\n")
    rc = run_all(a, quiet_note=True)
    if rc == 0:
        print("\n体检完成：上面「二、成分与流程检查」里 ✘ 先改，改完重跑一次。")
    return rc


def _chk(fails, cond, msg):
    print(("  ✔ " if cond else "  ✘ ") + msg)
    if not cond:
        fails.append(msg)


def builtin_check():
    """内置例子自检：规则算得对不对，不依赖任何文件"""
    print("内置例子自检（护肤流程自查）")
    fails = []

    def P(row, name, typ, ing="", time="晚", freq="每天", skin="不限"):
        skin_set, skin_bad = parse_skin(skin)
        times = parse_times(time)
        p = {"row": row, "name": name, "type": parse_type(typ), "type_raw": typ,
             "ing": ing, "time": times, "time_raw": time,
             "freq": parse_freq(freq), "freq_raw": freq,
             "skin": skin_set, "skin_raw": skin, "skin_bad": skin_bad}
        p.update(scan_ing(ing))
        p["step"] = STEP.get(p["type"]) if p["type"] else None
        p["status"] = []
        return p

    def has(probs, lv, kw):
        return any(p["lv"] == lv and kw in p["what"] for p in probs)

    print("\n例子 1：步骤排位与顺序倒挂")
    _chk(fails, parse_type("洗面奶") == "洁面" and parse_type("面霜") == "乳霜"
         and parse_type("防晒乳") == "防晒" and parse_type("睡眠面膜") == "面膜",
         "洗面奶→洁面、面霜→乳霜、防晒乳→防晒、睡眠面膜→面膜")
    _chk(fails, STEP["洁面"] == 1 and STEP["水"] == 2 and STEP["精华"] == 3
         and STEP["乳霜"] == 4 and STEP["防晒"] == 5, "内置顺序：洁面 1 → 水 2 → 精华 3 → 乳霜 4 → 防晒 5")
    _chk(fails, STEP["去角质"] == Decimal("1.5") and STEP["面膜"] == Decimal("3.5"),
         "去角质插在洁面后（1.5）、面膜插在精华后（3.5）")
    r = analyze([P(3, "洁面", "洁面", "氨基酸", "早"), P(4, "乳霜", "乳霜", "神经酰胺", "早"),
                 P(5, "精华", "精华", "烟酰胺 2%", "早")])
    _chk(fails, has(r["problems"], "⚠", "顺序倒挂"),
         "乳霜排在精华前面 → ⚠ 顺序倒挂")
    _chk(fails, has(r["problems"], "⚠", "「精华」（3 精华）"), "倒挂的问题点名说清哪一支排错")
    ok = analyze([P(3, "洁面", "洁面", "氨基酸", "早"), P(4, "精华", "精华", "烟酰胺 2%", "早"),
                  P(5, "乳霜", "乳霜", "神经酰胺", "早")])
    _chk(fails, not any("顺序倒挂" in p["what"] for p in ok["problems"]),
         "按 洁面→精华→乳霜 的顺序排 → 不报倒挂")
    _chk(fails, [p["name"] for p in ok["by_time"]["早"]] == ["洁面", "精华", "乳霜"],
         "流程表按步骤排序输出，不看表里的先后")

    print("\n例子 2：酸类与视黄醇同用")
    r2 = analyze([P(3, "水杨酸水", "水", "水杨酸 2%", "晚"),
                  P(4, "A 醇晚霜", "乳霜", "视黄醇 0.3%", "晚")])
    _chk(fails, has(r2["problems"], "✘", "酸类和视黄醇"), "同一晚酸 + A 醇 → ✘")
    r2b = analyze([P(3, "水杨酸水", "水", "水杨酸 2%", "晚"),
                   P(4, "A 醇晚霜", "乳霜", "视黄醇 0.3%", "早")])
    _chk(fails, not any("酸类和视黄醇" in p["what"] for p in r2b["problems"]),
         "一个早一个晚 → 不报同用（早间光敏另算）")

    print("\n例子 3：酸类叠加超过 2 种")
    r3 = analyze([P(3, "水杨酸水", "水", "水杨酸 2%", "晚"),
                  P(4, "果酸精华", "精华", "果酸 8%", "晚"),
                  P(5, "杏仁酸精华", "精华", "杏仁酸 5%", "晚")])
    _chk(fails, has(r3["problems"], "✘", "酸类叠加超过 2 种"), "水杨酸 + 果酸 + 杏仁酸 = 3 种 → ✘")
    r3b = analyze([P(3, "水杨酸水", "水", "水杨酸 2%", "晚"),
                   P(4, "果酸精华", "精华", "果酸 8%", "晚")])
    _chk(fails, not any("酸类叠加" in p["what"] for p in r3b["problems"]), "2 种酸 → 不报叠加")

    print("\n例子 4：高浓度维 C 与烟酰胺")
    r4 = analyze([P(3, "维C精华", "精华", "维生素C 15%", "早"),
                  P(4, "烟酰胺原液", "精华", "烟酰胺 10%", "早")])
    _chk(fails, has(r4["problems"], "✘", "维 C（> 10%）"), "维 C 15% + 烟酰胺 10% 同早 → ✘")
    r4b = analyze([P(3, "维C精华", "精华", "维生素C 8%", "早"),
                   P(4, "烟酰胺原液", "精华", "烟酰胺 10%", "早")])
    _chk(fails, not any("维 C（> 10%）" in p["what"] for p in r4b["problems"]),
         "维 C 8% 不算高浓度 → 不报")
    r4c = analyze([P(3, "维C精华", "精华", "维生素C", "早"),
                   P(4, "烟酰胺原液", "精华", "烟酰胺 10%", "早")])
    _chk(fails, has(r4c["problems"], "·", "没写浓度"), "维 C 没写浓度 → · 提示补浓度")

    print("\n例子 5：酒精配敏感肌、去角质与 A 醇同晚")
    r5 = analyze([P(3, "爽肤水", "水", "乙醇、金缕梅", "早", "每天", "敏感")])
    _chk(fails, has(r5["problems"], "⚠", "含酒精"), "含酒精 + 敏感肌 → ⚠")
    r5b = analyze([P(3, "去角质凝胶", "去角质", "水杨酸、磨砂", "晚", "每周 1 次"),
                   P(4, "A 醇精华", "精华", "视黄醇 0.2%", "晚")])
    _chk(fails, has(r5b["problems"], "✘", "去角质和 A 醇同一晚"), "去角质 + A 醇同晚 → ✘")

    print("\n例子 6：防晒缺失、频率过高、早间光敏")
    r6 = analyze([P(3, "洁面", "洁面", "氨基酸", "早"), P(4, "乳霜", "乳霜", "神经酰胺", "早")])
    _chk(fails, has(r6["problems"], "⚠", "早间没有防晒"), "早间没有防晒类型 → ⚠")
    r6b = analyze([P(3, "洁面", "洁面", "氨基酸", "早"), P(4, "防晒", "防晒", "氧化锌", "早")])
    _chk(fails, not any("没有防晒" in p["what"] for p in r6b["problems"]), "有防晒 → 不报缺失")
    r6c = analyze([P(3, "去角质", "去角质", "磨砂", "晚", "每周 3 次")])
    _chk(fails, has(r6c["problems"], "⚠", "超过 2 次/周"), "去角质每周 3 次 → ⚠")
    r6d = analyze([P(3, "去角质", "去角质", "磨砂", "晚", "每周 2 次"), P(4, "防晒", "防晒", "氧化锌", "早")])
    _chk(fails, not any("超过 2 次/周" in p["what"] for p in r6d["problems"]), "每周 2 次 → 不报")
    r6e = analyze([P(3, "A 醇霜", "乳霜", "视黄醇 0.2%", "晚", "每天", "敏感")])
    _chk(fails, has(r6e["problems"], "⚠", "每天用，而且适用肤质是敏感"), "A 醇每天 + 敏感 → ⚠")
    r6f = analyze([P(3, "A 醇霜", "乳霜", "视黄醇 0.2%", "早", "隔天")])
    _chk(fails, has(r6f["problems"], "✘", "早间用光敏成分"), "早间用 A 醇 → ✘")

    print("\n例子 7：频率写法")
    _chk(fails, parse_freq("每天") == 7 and parse_freq("每日一次") == 7, "每天 / 每日一次 = 每周 7 次")
    _chk(fails, parse_freq("隔天") == Decimal("3.5"), "隔天 = 每周 3.5 次")
    _chk(fails, parse_freq("每周 3 次") == 3 and parse_freq("一周三次") == 3,
         "每周 3 次 / 一周三次 = 3 次")
    _chk(fails, parse_freq("3 次/周") == 3, "3 次/周 也认")
    _chk(fails, parse_freq("每周") == 1, "每周（没说几次）= 1 次")
    _chk(fails, parse_freq("偶尔") is None, "偶尔 → 认不出，要提示改写")

    print("\n例子 8：数据校验")
    r8 = analyze([
        P(3, "神秘单品", "仪器", "硅胶", "早"),
        P(4, "无名精华", "精华", "", "早", "偶尔"),
        P(5, "氨基酸洁面", "洁面", "氨基酸", "早晚", "每天"),
        P(6, "氨基酸洁面", "洁面", "氨基酸", "早", "每天"),
        P(7, "喷雾", "防晒", "氧化锌", "早", "每天", "外油内干"),
    ])
    p8 = r8["problems"]
    _chk(fails, has(p8, "✘", "类型认不出：仪器"), "类型不认识 → ✘")
    _chk(fails, has(p8, "⚠", "主要成分为空"), "主要成分为空 → ⚠")
    _chk(fails, has(p8, "✘", "频率认不出：偶尔"), "频率写法认不出 → ✘")
    _chk(fails, has(p8, "⚠", "产品重名"), "产品重名 → ⚠")
    _chk(fails, has(p8, "✘", "适用肤质认不出"), "肤质认不出（外油内干）→ ✘")
    _chk(fails, r8["rows"][0]["step"] is None, "类型认不出的产品不排位")
    _chk(fails, parse_skin("痘痘肌")[0] == {"油"}, "痘痘肌按油皮算")
    _chk(fails, parse_skin("干、敏感")[0] == {"干", "敏感"}, "肤质可以多选")
    _chk(fails, parse_times("早晚") == {"早", "晚"} and parse_times("睡前") == {"晚"},
         "早晚 = 两段，睡前 = 晚")
    _chk(fails, parse_type("精华水") == "精华", "精华水按精华算（含「精华」）")

    print("\n例子 9：早晚产品混用（早间光敏、防晒排晚间）")
    r9 = analyze([P(3, "果酸水", "水", "果酸 5%", "早晚"),
                  P(4, "防晒", "防晒", "氧化锌", "早晚")])
    _chk(fails, has(r9["problems"], "✘", "早间用光敏成分"), "早晚各一次、含果酸 → 早间光敏 ✘")
    _chk(fails, has(r9["problems"], "·", "防晒排在晚间"), "防晒标了晚 → · 提示")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：步骤排位、顺序倒挂、六类成分冲突、防晒缺失、频率过高、"
          "早间光敏、频率写法、五类校验都对。")
    return 0


SAMPLE_ROWS = [
    # (产品, 类型, 主要成分, 使用时段, 频率, 适用肤质)
    ("氨基酸洁面", "洁面", "氨基酸表活、甘油", "早晚", "每天", "不限"),
    ("氨基酸洁面", "洁面", "氨基酸表活", "早", "每天", "不限"),
    ("水杨酸净痘水", "水", "水杨酸 2%", "晚", "隔天", "油"),
    ("果酸焕肤精华", "精华", "果酸 8%", "晚", "每周 2 次", "油"),
    ("杏仁酸精华", "精华", "杏仁酸 5%", "晚", "每周 2 次", "油"),
    ("视黄醇晚霜", "乳霜", "视黄醇 0.3%", "晚", "隔天", "不限"),
    ("维C亮肤精华", "精华", "维生素C 15%", "早", "每天", "不限"),
    ("烟酰胺原液", "精华", "烟酰胺 10%", "早", "每天", "不限"),
    ("物理防晒霜", "防晒", "氧化锌、二氧化钛", "早", "每天", "敏感"),
    ("清爽乳霜", "乳霜", "神经酰胺、角鲨烷", "早晚", "每天", "干"),
    ("酒精爽肤水", "水", "乙醇、金缕梅", "早", "每天", "敏感"),
    ("去角质凝胶", "去角质", "水杨酸、磨砂颗粒", "晚", "每周 3 次", "油"),
    ("睡眠面膜", "面膜", "玻尿酸、甘油", "晚", "每周 1 次", "干"),
    ("维A醇精华", "精华", "视黄醇 0.2%", "早", "隔天", "不限"),
    ("家用美容仪", "仪器", "硅胶", "早", "每周 2 次", "不限"),
    ("玻尿酸原液", "精华", "", "早", "偶尔", "不限"),
    ("防晒喷雾", "防晒", "氧化锌", "早", "隔天", "外油内干"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "产品清单.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "产品清单.xlsx"
    out = hk.new_path(out)
    head_fill = PatternFill("solid", fgColor="DCE6F1")

    wb = Workbook()
    ws = wb.active
    ws.title = "产品清单"
    ws["A1"] = "产品清单（示例，产品名和成分都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["产品", "类型", "主要成分", "使用时段", "频率", "适用肤质"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_ROWS, 4):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([20, 9, 26, 10, 11, 11], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "17 个产品，早、晚都有，基础流程能排出来。",
        "成分冲突：水杨酸 + 果酸 + 杏仁酸三种酸叠加（✘）；三种酸和视黄醇晚霜同一晚上（✘）；"
        "去角质凝胶和视黄醇晚霜同一晚（✘）；维C 15% 和烟酰胺 10% 同早（✘）。",
        "酒精爽肤水标了敏感肌（⚠）；去角质每周 3 次（⚠）。",
        "维A醇精华排在早间（✘ 早间用光敏成分）。",
        "顺序倒挂：清爽乳霜排在物理防晒后面、酒精爽肤水排在乳霜后面。",
        "产品重名：氨基酸洁面登记了两次。",
        "类型认不出：家用美容仪；成分为空、频率写「偶尔」：玻尿酸原液；肤质写「外油内干」：防晒喷雾。",
        "跑 report 产品清单.xlsx 看三份表；check 是不带文件的自检。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 88
    wb.save(str(out))

    print(f"已存：{out}（产品清单 17 行 + 说明）")
    print("故意留的：3 种酸叠加 1 处、酸 + A 醇同晚 1 处、去角质 + A 醇同晚 1 处、"
          "高浓度维 C + 烟酰胺 1 处、酒精配敏感肌 1 处、去角质频率过高 1 处、"
          "早间用 A 醇 1 处、顺序倒挂 2 处、重名 1 处、类型/成分/频率/肤质问题各 1 处。")
    print("\n接着跑：report 产品清单.xlsx")
    print("　　　　check（不带文件，内置例子自检）")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can = "能读写 Excel"
        except Exception:  # noqa: BLE001
            can, ok = "能 import，但写不了文件", False
        print(f"openpyxl {openpyxl.__version__}：{can}")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import hk_route as _hk
        mod = Path(getattr(_hk, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(_hk, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    try:
        from decimal import Decimal as _D
        if _D("0.1") + _D("0.2") != _D("0.3"):
            ok = False
            print("Decimal 算得不对，Python 环境有问题")
    except Exception:  # noqa: BLE001
        ok = False
        print("标准库 decimal 用不了")
    print("只用 openpyxl 和标准库，不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="hufu.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("report", help="出流程表、冲突清单、建议三份 Excel")
    c.add_argument("file", help="产品清单（xlsx/csv）")
    c.add_argument("--sheet", help="产品清单在 Excel 的第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置例子自检；带文件=体检并出表")
    c.add_argument("file", nargs="?", help="产品清单（不给就跑内置例子）")
    c.add_argument("--sheet")
    c.add_argument("--out-dir")

    c = s.add_parser("sample", help="造示例：产品清单.xlsx（含故意留的问题）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"report": cmd_report, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
