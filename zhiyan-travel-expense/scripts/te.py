"""差旅报销单：读差旅明细表（日期、姓名、职级、出发地、目的地、类别、金额、有无票据、票据号），
按城市级别和职级核住宿标准和每日补助，查住宿超标、补助多报、缺票、同一票据号重复报销、
同一人同一天出现在两个城市、住宿日期和行程对不上；出报销单 Excel（按人汇总、明细、超标表、
问题清单）和超标说明 Markdown。标准可以用内置默认，也可以读一份标准表。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("核对按表里的记录和所给标准算，是报销前的自查参考；能不能报、报多少以单位差旅制度和财务审核为准。")

# ---------- 默认标准（可用 --std 标准表覆盖） ----------

LEVEL1 = ("北京", "上海", "广州", "深圳")
LEVEL2 = ("天津", "重庆", "杭州", "南京", "成都", "武汉", "西安", "苏州", "厦门", "青岛", "宁波", "大连",
          "长沙", "郑州", "济南", "合肥", "福州", "沈阳", "哈尔滨", "长春", "昆明", "南宁", "南昌", "贵阳",
          "太原", "石家庄", "呼和浩特", "兰州", "西宁", "银川", "乌鲁木齐", "拉萨", "海口", "三亚")
RANKS = ("高管", "经理", "员工")
RANK_ALIAS = {
    "高管": ("高管", "总经理", "副总经理", "副总", "总裁", "副总裁", "总监", "董事", "vp", "cxo", "ceo", "cfo", "cto"),
    "经理": ("经理", "部门经理", "主管", "项目经理", "副经理", "组长", "高级经理"),
    "员工": ("员工", "职员", "专员", "工程师", "助理", "普通员工", "一般员工", "实习生"),
}
DEFAULT_STD = {   # (城市级别, 职级) -> (住宿上限/晚, 每日补助)
    ("一类", "高管"): (800, 150), ("一类", "经理"): (600, 120), ("一类", "员工"): (450, 100),
    ("二类", "高管"): (650, 130), ("二类", "经理"): (500, 100), ("二类", "员工"): (380, 80),
    ("三类", "高管"): (500, 110), ("三类", "经理"): (400, 90), ("三类", "员工"): (300, 70),
}

CATS = {"交通": ("交通", "城际交通", "长途交通", "机票", "飞机", "火车", "高铁", "动车", "火车票", "大巴", "车船", "往返交通"),
        "住宿": ("住宿", "酒店", "住宿费", "宾馆"),
        "补助": ("补助", "伙食补助", "出差补助", "差旅补助", "餐补", "补贴", "伙食补贴"),
        "市内交通": ("市内交通", "打车", "出租车", "网约车", "地铁", "公交", "市内", "市内交通费")}
NEED_TICKET = ("交通", "住宿", "市内交通", "其他")

ALIASES = {
    "date": ("日期", "发生日期", "费用日期", "出发日期", "时间", "入住日期"),
    "name": ("姓名", "报销人", "出差人", "员工姓名", "人员"),
    "rank": ("职级", "级别", "职务级别", "职位级别", "职务"),
    "from": ("出发地", "出发城市", "起点", "始发地", "出发"),
    "to": ("目的地", "到达地", "目的城市", "到达城市", "出差地", "城市", "地点"),
    "cat": ("类别", "费用类别", "费用类型", "类型", "项目", "科目"),
    "amt": ("金额", "报销金额", "费用金额", "金额元", "费用"),
    "nights": ("天数", "晚数", "间夜", "住宿天数", "住宿晚数", "补助天数"),
    "has": ("有无票据", "票据", "有票据", "是否有票", "有无发票", "发票"),
    "no": ("票据号", "发票号", "票号", "发票号码", "票据号码", "单号"),
    "note": ("备注", "说明", "事由"),
}
ROLE_ORDER = ["date", "name", "rank", "from", "to", "cat", "amt", "nights", "no", "has", "note"]
EXCLUDE = ("合计", "小计", "总计")


# ---------- 读表 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return re.sub(r"[\s:：]+", "", s)


def detect_columns(headers):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in ROLE_ORDER:
        for i, h in enumerate(hs):
            if i not in used and h and h in ALIASES[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(ROLE_ORDER):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h or any(t in h for t in EXCLUDE):
                continue
            hit = [a for a in ALIASES[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role not in found and i not in used:
            found[role] = i
            used.add(i)
    return found


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r)
        score = len(cols) + sum(3 for k in ("name", "date", "amt", "cat") if k in cols)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def load_sheets(f):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        import csv
        import io
        text = hk.read_text(f)
        delim = "\t" if text[:4000].count("\t") > text[:4000].count(",") else ","
        return {"CSV": [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)]}
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"{f.name} 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        return {n: [list(r) for r in wb[n].iter_rows(values_only=True)][:20000] for n in wb.sheetnames}
    finally:
        wb.close()


EXCEL_EPOCH = date(1899, 12, 30)
DATE_RE = re.compile(r"(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})|(?<!\d)(\d{4})(\d{2})(\d{2})(?!\d)")


def parse_date(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        x = int(v)
        if 19000101 <= x <= 21001231:
            v = str(x)
        elif 20000 <= x <= 80000:
            return EXCEL_EPOCH + timedelta(days=x)
        else:
            return None
    m = DATE_RE.search(str(v))
    if not m:
        return None
    g = [x for x in m.groups() if x]
    try:
        return date(int(g[0]), int(g[1]), int(g[2]))
    except ValueError:
        return None


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("¥", "").replace("￥", "").replace("元", "")
    try:
        return float(s) if s else None
    except ValueError:
        return None


def city_of(v):
    s = str(v or "").strip().replace(" ", "")
    s = re.sub(r"(市|地区)$", "", s)
    return s


def cat_of(v):
    s = norm(v)
    if not s:
        return None
    for k, al in CATS.items():
        if s in al:
            return k
    for k in ("市内交通", "住宿", "补助", "交通"):
        if any(a in s for a in CATS[k]):
            return k
    return "其他"


def has_ticket(v, no):
    s = str(v if v is not None else "").strip().lower()
    if s in ("无", "否", "没有", "n", "no", "×", "x", "0", "缺", "未提供", "false"):
        return False
    if s in ("有", "是", "y", "yes", "√", "1", "true", "已提供"):
        return True
    return bool(str(no or "").strip())


def rank_of(v, ranks):
    s = norm(v)
    if not s:
        return None, False
    for r in ranks:
        if s == norm(r):
            return r, True
    if set(ranks) == set(RANKS):
        for r, al in RANK_ALIAS.items():
            if s in al:
                return r, True
        for r in ("高管", "经理", "员工"):
            if any(a in s for a in RANK_ALIAS[r] if len(a) >= 2):
                return r, True
    return None, False


# ---------- 标准 ----------

class Std:
    def __init__(self):
        self.city = {c: "一类" for c in LEVEL1}
        self.city.update({c: "二类" for c in LEVEL2})
        self.default_level = "三类"
        self.table = dict(DEFAULT_STD)
        self.ranks = list(RANKS)
        self.levels = ["一类", "二类", "三类"]
        self.src = "内置默认标准"

    def level(self, city):
        return self.city.get(city_of(city), self.default_level)

    def get(self, city, rank):
        return self.table.get((self.level(city), rank))


def load_std(path):
    st = Std()
    if not path:
        return st
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv")
    sheets = load_sheets(f)
    got_std = False
    for name, rows in sheets.items():
        for i, r in enumerate(rows[:8]):
            hs = [norm(x) for x in (r or [])]
            ix = lambda *keys: next((j for j, h in enumerate(hs) if h and any(k in h for k in keys)), None)  # noqa: E731
            j_city, j_lv = ix("城市名", "城市"), ix("城市级别", "级别", "类别")
            j_rank, j_hot, j_al = ix("职级", "职务"), ix("住宿"), ix("补助", "补贴")
            if j_rank is not None and j_hot is not None and j_lv is not None:
                table, ranks, levels = {}, [], []
                for rr in rows[i + 1:]:
                    if not rr or rr[j_lv] is None or rr[j_rank] is None:
                        continue
                    lv, rk = str(rr[j_lv]).strip(), str(rr[j_rank]).strip()
                    hot = to_num(rr[j_hot])
                    al = to_num(rr[j_al]) if j_al is not None and j_al < len(rr) else None
                    if hot is None:
                        continue
                    table[(lv, rk)] = (hot, al or 0)
                    ranks += [rk] if rk not in ranks else []
                    levels += [lv] if lv not in levels else []
                if table:
                    st.table, st.ranks, st.levels, got_std = table, ranks, levels, True
                break
            if j_city is not None and j_lv is not None and j_city != j_lv and j_rank is None:
                city = {}
                for rr in rows[i + 1:]:
                    if not rr or rr[j_city] is None or rr[j_lv] is None:
                        continue
                    c, lv = city_of(rr[j_city]), str(rr[j_lv]).strip()
                    if c in ("其他", "其它", "其余", "其他城市"):
                        st.default_level = lv
                    else:
                        city[c] = lv
                if city:
                    st.city = city
                break
    if not got_std:
        raise hk.UserError(f"{f.name} 里没认出标准表：要一张表有「城市级别、职级、住宿上限、每日补助」四列，sample 造的就是这个样子")
    st.src = f.name
    return st


# ---------- 核对 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = load_sheets(f)
    best = None
    for name, rows in sheets.items():
        if a.sheet and name != a.sheet:
            continue
        if not rows:
            continue
        h, cols = find_header(rows)
        score = len(cols) + sum(3 for k in ("name", "date", "amt", "cat") if k in cols)
        if best is None or score > best[0]:
            best = (score, name, rows, h, cols)
    if best is None:
        raise hk.UserError(f"没有叫「{a.sheet}」的表" if a.sheet else "这个文件是空的")
    _, sheet, rows, h, cols = best
    for k, nm in (("date", "日期"), ("name", "姓名"), ("cat", "类别"), ("amt", "金额")):
        if k not in cols:
            raise hk.UserError(f"没认出「{nm}」列：表头写上 日期、姓名、职级、出发地、目的地、类别、金额、有无票据、票据号")
    std = load_std(a.std)
    recs = []
    for i, r in enumerate(rows[h + 1:], h + 2):
        def g(k):
            j = cols.get(k)
            return r[j] if j is not None and j < len(r) else None
        if all(x is None or str(x).strip() == "" for x in r):
            continue
        if any(t in str(x or "") for x in r[:3] for t in EXCLUDE):
            continue
        raw_cat = g("cat")
        rec = {"row": i, "date_raw": g("date"), "date": parse_date(g("date")),
               "name": str(g("name") or "").strip(), "rank_raw": str(g("rank") or "").strip(),
               "from": city_of(g("from")), "to": city_of(g("to")),
               "cat_raw": str(raw_cat or "").strip(), "cat": cat_of(raw_cat),
               "amt_raw": g("amt"), "amt": to_num(g("amt")),
               "nights": to_num(g("nights")), "no": str(g("no") or "").strip(),
               "note": str(g("note") or "").strip(), "flags": [], "cut": 0.0}
        rec["has"] = has_ticket(g("has"), rec["no"]) if "has" in cols or "no" in cols else None
        rec["rank"], _ = rank_of(rec["rank_raw"], std.ranks)
        recs.append(rec)
    if not recs:
        raise hk.UserError("表头认出来了，但一行明细也没读到")
    return f, sheet, cols, std, recs


def analyze(recs, std):
    """返回 (问题列表, 超标列表, 行程)；问题 = dict(lv, kind, name, date, rows, what, fix)"""
    prob, over = [], []

    def add(lv, kind, rec_or_name, what, fix, rows=None, d=None):
        if isinstance(rec_or_name, dict):
            prob.append({"lv": lv, "kind": kind, "name": rec_or_name["name"], "date": rec_or_name["date"],
                         "rows": [rec_or_name["row"]], "what": what, "fix": fix})
            rec_or_name["flags"].append(kind)
        else:
            prob.append({"lv": lv, "kind": kind, "name": rec_or_name, "date": d, "rows": rows or [],
                         "what": what, "fix": fix})

    # 1. 基础字段
    for r in recs:
        if r["date"] is None:
            add("✘", "日期认不出", r, f"日期「{r['date_raw'] or '空'}」认不出", "写成 2026-11-03 这种带年份的格式")
        if not r["name"]:
            add("✘", "姓名为空", r, "姓名没填", "补上报销人姓名")
        if r["amt"] is None or r["amt"] <= 0:
            add("✘", "金额不对", r, f"金额「{r['amt_raw'] if r['amt_raw'] is not None else '空'}」不是正数", "填正数，单位元")
        if r["rank"] is None:
            add("⚠", "职级认不出", r, f"职级「{r['rank_raw'] or '空'}」不在标准里（{'、'.join(std.ranks)}），按最低一档核",
                "职级写成标准表里的名字，或在标准表里加上这一档")
        if r["cat"] is None:
            add("✘", "类别为空", r, "类别没填，不知道按什么标准核", "填 交通 / 住宿 / 补助 / 市内交通")
            r["cat"] = "其他"
        elif r["cat"] == "其他":
            add("⚠", "类别认不出", r, f"类别「{r['cat_raw']}」不是交通/住宿/补助/市内交通，单独列在其他",
                "改成四类之一；确实是其他费用（如会务费）就保留")
        if r["cat"] == "交通" and (not r["from"] or not r["to"]):
            add("⚠", "行程不全", r, "交通这行没写出发地或目的地，行程和同天两城没法核", "补全出发地和目的地")
        if r["cat"] in ("住宿", "补助", "市内交通") and not r["to"]:
            add("⚠", "城市缺", r, f"{r['cat']}这行没写目的地，不知道按哪个城市级别核", "目的地写出差所在城市")
        if r["cat"] in NEED_TICKET and r["has"] is False and r["amt"]:
            add("✘", "缺票", r, f"{r['cat']} {r['amt']:,.2f} 元没有票据", "补发票或行程单；确实丢了按单位规定写情况说明")
            r["noticket"] = r["amt"]
        if r["cat"] == "住宿" and r["nights"] is not None and (r["nights"] <= 0 or r["nights"] != int(r["nights"])):
            add("✘", "晚数不对", r, f"住宿晚数「{r['nights']:g}」不对", "写正整数，住几晚写几")
    lowest = std.ranks[-1]

    def rank(r):
        return r["rank"] or lowest

    # 2. 重复票据号
    by_no = defaultdict(list)
    for r in recs:
        if r["no"]:
            by_no[r["no"]].append(r)
    for no, rs in by_no.items():
        if len(rs) > 1:
            first = rs[0]
            for r in rs[1:]:
                add("✘", "重复票据", r, f"票据号 {no} 和第 {first['row']} 行（{first['name']}）重复，第二次起不能再报",
                    "删掉重复的那行；不是同一张票就核对票据号有没有抄错")
                if r["amt"]:
                    r["cut"] += r["amt"]
                    over.append({"kind": "重复报销", "name": r["name"], "date": r["date"], "city": r["to"],
                                 "row": r["row"], "claim": r["amt"], "std": 0, "over": r["amt"],
                                 "why": f"票据号 {no} 已在第 {first['row']} 行报过"})

    # 3. 行程：按人按日找所在城市
    people = defaultdict(list)
    for r in recs:
        if r["name"] and r["date"]:
            people[r["name"]].append(r)
    trips = []
    for name, rs in people.items():
        rs.sort(key=lambda x: (x["date"], x["row"]))
        legs = [r for r in rs if r["cat"] == "交通" and r["from"] and r["to"]]
        home = legs[0]["from"] if legs else None
        # 同人同天两城
        day = defaultdict(list)
        for r in rs:
            day[r["date"]].append(r)
        for d, ds in sorted(day.items()):
            dl = [r for r in ds if r["cat"] == "交通" and r["from"] and r["to"]]
            stay = {r["to"] for r in ds if r["cat"] in ("住宿", "市内交通", "补助") and r["to"]}
            ok = set()
            for r in dl:
                ok |= {r["from"], r["to"]}
            dl_sorted = sorted(dl, key=lambda x: x["row"])
            broken = any(dl_sorted[i]["to"] != dl_sorted[i + 1]["from"] for i in range(len(dl_sorted) - 1)) \
                and not _chain(dl)
            bad = sorted(stay - ok) if dl else (sorted(stay) if len(stay) > 1 else [])
            if broken or bad:
                cities = sorted(stay | ok)
                add("✘", "同天两城", name,
                    f"{d.isoformat()} 同时出现在 {'、'.join(cities)}"
                    + ("（交通接不上）" if broken else "") + "，人不可能同一天在这几个地方住宿或用车",
                    "核对日期是不是写错了；跨城当天应有一张对应的交通票", rows=[r["row"] for r in ds], d=d)
                for r in ds:
                    r["flags"].append("同天两城")
        # 划分行程：从离开 home 到回到 home
        cur = None
        for r in legs:
            if cur is None:
                cur = {"name": name, "rank": rank(r), "home": home, "start": r["date"], "end": None,
                       "legs": [], "rows": []}
                trips.append(cur)
            cur["legs"].append(r)
            if r["to"] == home:
                cur["end"] = r["date"]
                cur = None
        ptrips = [t for t in trips if t["name"] == name]
        for r in rs:
            t = next((t for t in ptrips if t["start"] <= r["date"] <= (t["end"] or date.max)), None)
            if t is None:
                if r["cat"] != "交通":
                    add("⚠", "不在行程内", r, f"{r['date'].isoformat()} 的{r['cat']}不在任何一段往返行程里",
                        "补上去程/返程交通，或核对日期")
                continue
            t["rows"].append(r)
        for t in ptrips:
            if t["end"] is None:
                t["end"] = max(x["date"] for x in t["rows"])
                t["open"] = True
                add("⚠", "没有返程", name, f"{t['start'].isoformat()} 出发的行程没找到回 {home} 的交通，"
                    f"按最后一条记录 {t['end'].isoformat()} 结束算", "补上返程交通；自驾或别人报销的写在备注",
                    rows=[x["row"] for x in t["legs"]], d=t["start"])

    # 4. 每段行程：逐日所在城市、住宿连续、补助
    for t in trips:
        loc = {}
        cur_city = t["home"]
        legs_by_day = defaultdict(list)
        for r in t["legs"]:
            legs_by_day[r["date"]].append(r)
        d = t["start"]
        while d <= t["end"]:
            if d in legs_by_day:
                last = sorted(legs_by_day[d], key=lambda x: x["row"])[-1]
                cur_city = last["to"] if last["to"] != t["home"] else last["from"]
            loc[d] = cur_city
            d += timedelta(days=1)
        t["loc"] = loc
        t["days"] = (t["end"] - t["start"]).days + 1
        t["cities"] = list(dict.fromkeys(c for c in loc.values() if c and c != t["home"]))
        # 住宿
        nights = defaultdict(list)
        for r in t["rows"]:
            if r["cat"] != "住宿":
                continue
            n = int(r["nights"]) if r["nights"] and r["nights"] > 0 and r["nights"] == int(r["nights"]) else 1
            for k in range(n):
                nights[r["date"] + timedelta(days=k)].append(r)
            if r["amt"]:
                cap = std.get(r["to"], rank(r))
                if cap:
                    per = r["amt"] / n
                    if per > cap[0] + 0.004:
                        ov = round((per - cap[0]) * n, 2)
                        r["cut"] += ov
                        r["flags"].append("住宿超标")
                        over.append({"kind": "住宿超标", "name": r["name"], "date": r["date"], "city": r["to"],
                                     "row": r["row"], "claim": r["amt"], "std": cap[0] * n, "over": ov,
                                     "why": f"{std.level(r['to'])}城市·{rank(r)}，每晚上限 {cap[0]:g} 元，"
                                            f"实际每晚 {per:,.2f} 元 × {n} 晚"})
                        prob.append({"lv": "⚠", "kind": "住宿超标", "name": r["name"], "date": r["date"],
                                     "rows": [r["row"]], "what": f"{r['to']} 每晚 {per:,.2f} 元，超标准 {cap[0]:g} 元，"
                                     f"共超 {ov:,.2f} 元", "fix": "超出部分自理，或附领导审批的超标说明"})
        need = [t["start"] + timedelta(days=k) for k in range(t["days"] - 1)] if not t.get("open") else \
            [t["start"] + timedelta(days=k) for k in range(t["days"])]
        for d, rs in nights.items():
            if len(rs) > 1:
                add("✘", "住宿重叠", t["name"], f"{d.isoformat()} 这一晚有 {len(rs)} 条住宿（第 "
                    f"{'、'.join(str(x['row']) for x in rs)} 行）", "同一晚只能报一间，删掉重复的", rows=[x["row"] for x in rs], d=d)
            elif d not in need:
                add("⚠", "住宿不连续", t["name"], f"{d.isoformat()} 这一晚的住宿在行程（{t['start'].isoformat()}–"
                    f"{t['end'].isoformat()}，返程当天不住）之外", "核对入住日期和晚数，或补上对应交通",
                    rows=[x["row"] for x in rs], d=d)
            elif rs[0]["to"] and loc.get(d) and rs[0]["to"] != loc[d]:
                add("⚠", "住宿城市不符", t["name"], f"{d.isoformat()} 按交通应在 {loc[d]}，住宿却在 {rs[0]['to']}",
                    "核对住宿城市或交通日期", rows=[rs[0]["row"]], d=d)
        gap = [d for d in need if d not in nights and loc.get(d) != t["home"]]
        if gap and nights:
            add("⚠", "住宿不连续", t["name"], f"行程 {t['start'].isoformat()}–{t['end'].isoformat()} 中 "
                f"{'、'.join(d.strftime('%m-%d') for d in gap)} 这几晚没有住宿记录",
                "漏报就补上；住亲友家、坐夜车的在备注写明", rows=[x["row"] for x in t["rows"] if x["cat"] == "住宿"], d=gap[0])
        t["gap"] = gap
        # 补助：按逐日所在城市的级别、出差人职级
        allowed = 0.0
        for d, c in loc.items():
            cap = std.get(c, t["rank"]) if c else None
            allowed += cap[1] if cap else 0
        t["allow_std"] = round(allowed, 2)
        claimed = [r for r in t["rows"] if r["cat"] == "补助" and r["amt"]]
        t["allow_claim"] = round(sum(r["amt"] for r in claimed), 2)
        if claimed and t["allow_claim"] > t["allow_std"] + 0.004:
            ov = round(t["allow_claim"] - t["allow_std"], 2)
            claimed[-1]["cut"] += ov
            claimed[-1]["flags"].append("补助超标")
            over.append({"kind": "补助超标", "name": t["name"], "date": t["start"], "city": "、".join(t["cities"]),
                         "row": claimed[-1]["row"], "claim": t["allow_claim"], "std": t["allow_std"], "over": ov,
                         "why": f"出差 {t['days']} 天（{t['start'].isoformat()}–{t['end'].isoformat()}，头尾都算），"
                                f"按逐日城市标准应为 {t['allow_std']:,.2f} 元"})
            prob.append({"lv": "⚠", "kind": "补助超标", "name": t["name"], "date": t["start"],
                         "rows": [r["row"] for r in claimed],
                         "what": f"补助报了 {t['allow_claim']:,.2f} 元，{t['days']} 天标准 {t['allow_std']:,.2f} 元，"
                                 f"多 {ov:,.2f} 元", "fix": "按出差天数和城市标准改金额"})
        elif t["allow_claim"] + 0.004 < t["allow_std"]:
            prob.append({"lv": "·", "kind": "补助少报", "name": t["name"], "date": t["start"], "rows": [],
                         "what": f"{t['start'].isoformat()} 起 {t['days']} 天，补助标准 {t['allow_std']:,.2f} 元，"
                                 f"只报了 {t['allow_claim']:,.2f} 元", "fix": "按单位规定可补报差额"})
    lvo = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (lvo[p["lv"]], p["kind"], p["name"], p["date"] or date.min))
    return prob, over, trips


def _chain(legs):
    """同一天多段交通能不能首尾接上（任意顺序）"""
    from itertools import permutations
    if len(legs) > 5:
        return True
    return any(all(p[i]["to"] == p[i + 1]["from"] for i in range(len(p) - 1)) for p in permutations(legs))


def per_person(recs, trips, over):
    out = {}
    for r in recs:
        if not r["name"]:
            continue
        p = out.setdefault(r["name"], {"name": r["name"], "rank": r["rank"] or r["rank_raw"], "交通": 0.0, "住宿": 0.0,
                                       "补助": 0.0, "市内交通": 0.0, "其他": 0.0, "claim": 0.0, "cut": 0.0,
                                       "noticket": 0.0, "n": 0, "issues": 0})
        if r["amt"]:
            p[r["cat"] if r["cat"] in p else "其他"] += r["amt"]
            p["claim"] += r["amt"]
            p["cut"] += r["cut"]
            p["noticket"] += r.get("noticket", 0)
        p["n"] += 1
    for p in out.values():
        ts = [t for t in trips if t["name"] == p["name"]]
        p["trips"] = "；".join(f"{t['start'].strftime('%m-%d')}–{t['end'].strftime('%m-%d')} "
                              f"{t['home']}→{'→'.join(t['cities']) or '?'}" for t in ts)
        p["days"] = sum(t["days"] for t in ts)
        p["ok"] = round(p["claim"] - p["cut"] - p["noticket"], 2)
    return list(out.values())


# ---------- 输出 ----------

def write_xlsx(out, f, sheet, recs, prob, over, trips, std, people):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    hf = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    wb = Workbook()

    def sheet_of(ws, title, head, rows, widths, money_cols=(), top=None):
        ws.title = title
        r0 = 1
        if top:
            for t in top:
                ws.cell(r0, 1, t).font = Font(bold=(r0 == 1), size=12 if r0 == 1 else 11)
                r0 += 1
            r0 += 1
        for j, h in enumerate(head, 1):
            c = ws.cell(r0, j, h)
            c.font = Font(bold=True)
            c.fill = hf
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        for i, row in enumerate(rows, r0 + 1):
            for j, v in enumerate(row, 1):
                c = ws.cell(i, j, v)
                if isinstance(v, date):
                    c.number_format = "yyyy-mm-dd"
                elif j in money_cols and isinstance(v, (int, float)):
                    c.number_format = "#,##0.00"
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = ws.cell(r0 + 1, 2)
        return r0

    tot = {k: round(sum(p[k] for p in people), 2) for k in ("claim", "cut", "noticket", "ok")}
    ws = wb.active
    rows = [[p["name"], p["rank"], p["trips"], p["days"], round(p["交通"], 2), round(p["住宿"], 2), round(p["补助"], 2),
             round(p["市内交通"], 2), round(p["其他"], 2), round(p["claim"], 2), round(p["cut"], 2),
             round(p["noticket"], 2), p["ok"], p["n"]] for p in people]
    rows.append(["合计", "", "", sum(p["days"] for p in people)] +
                [round(sum(p[k] for p in people), 2) for k in ("交通", "住宿", "补助", "市内交通", "其他")] +
                [tot["claim"], tot["cut"], tot["noticket"], tot["ok"], sum(p["n"] for p in people)])
    r0 = sheet_of(ws, "按人汇总",
                  ["姓名", "职级", "行程", "出差天数", "交通", "住宿", "补助", "市内交通", "其他", "申报合计",
                   "超标/重复扣减", "缺票待补", "核定可报", "明细行数"],
                  rows, [9, 7, 40, 8, 11, 11, 10, 10, 9, 12, 12, 11, 12, 8], money_cols=range(5, 14),
                  top=[f"差旅报销单（{f.name} · {sheet}）",
                       f"共 {len(people)} 人、{len(trips)} 段行程，申报 {tot['claim']:,.2f} 元，超标/重复扣减 {tot['cut']:,.2f} 元，"
                       f"缺票待补 {tot['noticket']:,.2f} 元，核定可报 {tot['ok']:,.2f} 元",
                       f"标准：{std.src}；核定可报 = 申报 − 超标和重复 − 缺票（补票后可加回）。{DISCLAIM}"])
    last = r0 + len(rows)
    for j in range(1, 15):
        ws.cell(last, j).font = Font(bold=True)

    ws = wb.create_sheet()
    rows = []
    for r in recs:
        cap = std.get(r["to"], r["rank"] or std.ranks[-1]) if r["to"] else None
        stdv = (cap[0] if r["cat"] == "住宿" else cap[1] if r["cat"] == "补助" else None) if cap else None
        rows.append([r["row"], r["date"] or r["date_raw"], r["name"], r["rank_raw"], r["from"], r["to"],
                     std.level(r["to"]) if r["to"] else "", r["cat_raw"], r["amt"],
                     int(r["nights"]) if r["nights"] else None,
                     "有" if r["has"] else ("无" if r["has"] is False else ""), r["no"], stdv,
                     round(r["cut"], 2) or None, "；".join(dict.fromkeys(r["flags"])), r["note"]])
    r0 = sheet_of(ws, "明细", ["原行号", "日期", "姓名", "职级", "出发地", "目的地", "城市级别", "类别", "金额",
                              "晚数/天数", "票据", "票据号", "标准(晚/天)", "扣减", "核对标记", "备注"],
                  rows, [7, 11, 8, 7, 8, 8, 8, 9, 10, 8, 6, 16, 10, 9, 22, 18], money_cols=(9, 13, 14))
    for i, r in enumerate(recs, r0 + 1):
        if r["flags"]:
            ws.cell(i, 15).fill = red if any(x in ("重复票据", "同天两城", "缺票", "住宿重叠") for x in r["flags"]) else yellow

    ws = wb.create_sheet()
    rows = [[o["kind"], o["name"], o["date"], o["city"], o["row"], o["claim"], o["std"], o["over"], o["why"]]
            for o in sorted(over, key=lambda x: (x["name"], x["date"] or date.min))]
    rows.append(["合计", "", "", "", "", round(sum(o["claim"] for o in over), 2), "",
                 round(sum(o["over"] for o in over), 2), ""])
    sheet_of(ws, "超标表", ["类型", "姓名", "日期", "城市", "原行号", "申报", "标准", "超出", "说明"],
             rows, [10, 8, 11, 12, 7, 11, 11, 11, 56], money_cols=(6, 7, 8))

    ws = wb.create_sheet()
    rows = [[p["lv"], p["kind"], p["name"], p["date"], "、".join(map(str, p["rows"])), p["what"], p["fix"]] for p in prob]
    sheet_of(ws, "问题清单", ["级别", "类型", "姓名", "日期", "原行号", "问题", "怎么改"],
             rows, [6, 11, 8, 11, 12, 60, 44])

    ws = wb.create_sheet()
    rows = [[lv, rk, std.table[(lv, rk)][0], std.table[(lv, rk)][1]] for lv in std.levels for rk in std.ranks
            if (lv, rk) in std.table]
    top = ["本次使用的差旅标准（" + std.src + "）"]
    sheet_of(ws, "标准", ["城市级别", "职级", "住宿上限(元/晚)", "每日补助(元/天)"], rows, [10, 8, 16, 16], top=top)
    wb.save(str(out))


def write_md(out, f, people, over, prob, trips, std):
    w = []
    a = w.append
    tot = {k: round(sum(p[k] for p in people), 2) for k in ("claim", "cut", "noticket", "ok")}
    a("# 差旅超标说明\n")
    a(f"> 数据：{f.name}；标准：{std.src}。{DISCLAIM}\n")
    a("## 一、结论\n")
    a(f"- {len(people)} 人、{len(trips)} 段行程，申报 **{tot['claim']:,.2f} 元**，核定可报 **{tot['ok']:,.2f} 元**。")
    a(f"- 超标和重复报销扣减 {tot['cut']:,.2f} 元（{len(over)} 笔），缺票待补 {tot['noticket']:,.2f} 元。")
    a(f"- 必须改的 {sum(1 for p in prob if p['lv'] == '✘')} 条，留意的 {sum(1 for p in prob if p['lv'] == '⚠')} 条。\n")
    a("## 二、按人\n")
    a("| 姓名 | 职级 | 行程 | 天数 | 申报 | 扣减 | 缺票 | 核定可报 |")
    a("|---|---|---|---:|---:|---:|---:|---:|")
    for p in people:
        a(f"| {p['name']} | {p['rank']} | {p['trips'] or '—'} | {p['days']} | {p['claim']:,.2f} | {p['cut']:,.2f} | "
          f"{p['noticket']:,.2f} | {p['ok']:,.2f} |")
    a("\n## 三、超标明细\n")
    if over:
        for o in over:
            a(f"- **{o['name']}** {o['date'].isoformat() if o['date'] else ''} {o['city']}·{o['kind']}：申报 "
              f"{o['claim']:,.2f} 元，标准 {o['std']:,.2f} 元，超出 **{o['over']:,.2f} 元**。{o['why']}。")
    else:
        a("没有超标。")
    a("\n## 四、要处理的问题\n")
    for lv, head in (("✘", "必须改"), ("⚠", "留意"), ("·", "提醒")):
        ps = [p for p in prob if p["lv"] == lv]
        if not ps:
            continue
        a(f"**{lv} {head}（{len(ps)}）**\n")
        for p in ps:
            a(f"- [{p['kind']}] {p['name']} {p['date'].isoformat() if p['date'] else ''}"
              f"（第 {'、'.join(map(str, p['rows'])) or '—'} 行）：{p['what']}。怎么改：{p['fix']}")
        a("")
    a("## 五、超标说明模板（需要领导审批时用）\n")
    for o in [o for o in over if o["kind"] != "重复报销"][:5]:
        a(f"> {o['name']} 于 {o['date'].isoformat() if o['date'] else ''} 在 {o['city']} 出差，{o['kind']} "
          f"{o['over']:,.2f} 元。原因：______（如会议指定酒店、当地旺季无标准内房源）。申请按实际金额报销 / 超出部分自理。\n")
    a("## 六、口径\n")
    a("- 城市级别：一类 北京、上海、广州、深圳；二类 其他省会和计划单列市等（见标准页）；其余三类。用 `--std` 可换成单位自己的标准。")
    a("- 住宿：按目的地城市级别 × 出差人职级的每晚上限核；一行住多晚的写「晚数」，按每晚均价比较，超出部分 × 晚数为超标。")
    a("- 补助：每段行程从出发当天到返程当天（头尾都算）逐日按所在城市级别的每日补助累计；报多了算超标，报少了只提醒。")
    a("- 行程：每人第一段交通的出发地当作常住地，回到常住地算一段行程结束；返程当天不需要住宿。")
    a("- 缺票：交通、住宿、市内交通、其他四类要票据；补助不要。缺票金额暂不计入可报，补票后加回。")
    a("- 重复票据：同一票据号第二次出现起整行扣减。同天两城：同一人同一天的住宿、市内交通、补助所在城市不在当天交通的起止城市里。")
    out.write_text("\n".join(w) + "\n", encoding="utf-8")


# ---------- 命令 ----------

def head_info(f, sheet, cols, std, recs):
    names = {"date": "日期", "name": "姓名", "rank": "职级", "from": "出发地", "to": "目的地", "cat": "类别",
             "amt": "金额", "nights": "晚数", "has": "有无票据", "no": "票据号", "note": "备注"}
    print(f"读表：{f.name}（工作表「{sheet}」）　{len(recs)} 行，{len({r['name'] for r in recs if r['name']})} 人")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(names[k] for k in ROLE_ORDER if k in cols))
    print(f"标准：{std.src}（{len(std.levels)} 个城市级别 × {len(std.ranks)} 个职级）")


def cmd_report(a):
    f, sheet, cols, std, recs = load(a)
    prob, over, trips = analyze(recs, std)
    people = per_person(recs, trips, over)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "差旅报销单.xlsx")
    md = hk.new_path(out_dir / "超标说明.md")
    write_xlsx(xls, f, sheet, recs, prob, over, trips, std, people)
    write_md(md, f, people, over, prob, trips, std)
    head_info(f, sheet, cols, std, recs)
    print()
    for p in people:
        print(f"  {p['name']}（{p['rank']}）{p['days']} 天：申报 {p['claim']:,.2f}，扣减 {p['cut']:,.2f}，"
              f"缺票 {p['noticket']:,.2f}，可报 {p['ok']:,.2f}")
    print(f"\n超标/重复 {len(over)} 笔，共 {sum(o['over'] for o in over):,.2f} 元：")
    for o in over[:8]:
        print(f"  【{o['kind']}】{o['name']} {o['date'].isoformat() if o['date'] else ''} {o['city']}："
              f"超出 {o['over']:,.2f}（{o['why']}）")
    bad = sum(1 for p in prob if p["lv"] == "✘")
    print(f"\n问题：✘ {bad} 条，⚠ {sum(1 for p in prob if p['lv'] == '⚠')} 条" + ("（跑 check 看怎么改）" if bad else ""))
    print("\n已生成：")
    print(f"  {xls}")
    print("    5 张表：按人汇总、明细（带核对标记）、超标表、问题清单、标准")
    print(f"  {md}")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    f, sheet, cols, std, recs = load(a)
    prob, over, trips = analyze(recs, std)
    head_info(f, sheet, cols, std, recs)
    print(f"行程：{len(trips)} 段")
    for lv, head in (("✘", "必须改：缺票、重复报销、日期冲突，不改报不了"), ("⚠", "留意：超标、行程和住宿对不上"),
                     ("·", "提醒：不算错")):
        ps = [p for p in prob if p["lv"] == lv]
        print(f"\n{lv} {head}（{len(ps)}）")
        for i, p in enumerate(ps, 1):
            print(f"  {i}. [{p['kind']}] {p['name']} {p['date'].isoformat() if p['date'] else ''}"
                  f"（第 {'、'.join(map(str, p['rows'])) or '—'} 行）　{p['what']}")
            print(f"     怎么改：{p['fix']}")
    bad = sum(1 for p in prob if p["lv"] == "✘")
    print(f"\n合计：✘ {bad} 条，⚠ {sum(1 for p in prob if p['lv'] == '⚠')} 条，· {sum(1 for p in prob if p['lv'] == '·')} 条")
    print("先把 ✘ 改掉再跑 report；超标的要么改金额，要么附审批说明。" if bad else "✘ 没有；可以跑 report 出报销单。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    out_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    fill = PatternFill("solid", fgColor="DCE6F1")
    d0 = date(date.today().year, date.today().month, 1) - timedelta(days=30)
    d0 = d0 - timedelta(days=d0.weekday())       # 上个月某个周一

    def D(k):
        return d0 + timedelta(days=k)

    rows = [
        # 王磊（经理）：北京 → 上海 3 天，住宿 2 晚（第 2 晚超标），补助 3 天
        (D(0), "王磊", "经理", "北京", "上海", "交通", 553, None, "有", "E2026110001", "高铁二等座"),
        (D(0), "王磊", "经理", "", "上海", "住宿", 580, 1, "有", "H2026110001", ""),
        (D(1), "王磊", "经理", "", "上海", "住宿", 760, 1, "有", "H2026110002", "会议酒店"),
        (D(1), "王磊", "经理", "", "上海", "市内交通", 86.5, None, "有", "T2026110001", "打车"),
        (D(2), "王磊", "经理", "上海", "北京", "交通", 553, None, "有", "E2026110002", ""),
        (D(2), "王磊", "经理", "", "上海", "补助", 360, 3, "", "", "3 天"),
        # 李娜（员工）：北京 → 成都 → 西安 → 北京，5 天
        (D(7), "李娜", "员工", "北京", "成都", "交通", 1320, None, "有", "F2026110003", "机票"),
        (D(7), "李娜", "员工", "", "成都", "住宿", 760, 2, "有", "H2026110003", "2 晚"),
        (D(9), "李娜", "员工", "成都", "西安", "交通", 263, None, "有", "E2026110004", ""),
        (D(9), "李娜", "员工", "", "西安", "住宿", 350, 1, "有", "H2026110004", ""),
        (D(9), "李娜", "员工", "", "成都", "市内交通", 45, None, "有", "T2026110002", "去车站"),
        (D(10), "李娜", "员工", "", "西安", "住宿", 360, 1, "有", "H2026110005", ""),
        (D(10), "李娜", "员工", "", "成都", "市内交通", 38, None, "有", "T2026110003", "打车"),
        (D(11), "李娜", "员工", "西安", "北京", "交通", 515, None, "有", "E2026110005", ""),
        (D(11), "李娜", "员工", "", "西安", "补助", 400, 5, "", "", "5 天"),
        # 张强（员工）：北京 → 杭州 4 天，第 2 晚没住宿记录，打车缺票，重复票据号
        (D(14), "张强", "员工", "北京", "杭州", "交通", 626, None, "有", "E2026110006", ""),
        (D(14), "张强", "员工", "", "杭州", "住宿", 360, 1, "有", "H2026110006", ""),
        (D(16), "张强", "员工", "", "杭州", "住宿", 360, 1, "有", "H2026110006", "和上面同一张发票"),
        (D(16), "张强", "员工", "", "杭州", "市内交通", 72, None, "无", "", "发票丢了"),
        (D(17), "张强", "员工", "杭州", "北京", "交通", 626, None, "有", "E2026110007", ""),
        (D(17), "张强", "员工", "", "杭州", "补助", 320, 4, "", "", "4 天"),
        # 赵敏（高管）：北京 → 深圳 2 天，正常
        (D(21), "赵敏", "总监", "北京", "深圳", "交通", 1680, None, "有", "F2026110008", "机票"),
        (D(21), "赵敏", "总监", "", "深圳", "住宿", 780, 1, "有", "H2026110008", ""),
        (D(22), "赵敏", "总监", "", "深圳", "市内交通", 120, None, "有", "T2026110004", ""),
        (D(22), "赵敏", "总监", "深圳", "北京", "交通", 1680, None, "有", "F2026110009", ""),
        (D(22), "赵敏", "总监", "", "深圳", "补助", 300, 2, "", "", ""),
    ]
    head = ["日期", "姓名", "职级", "出发地", "目的地", "类别", "金额（元）", "晚数/天数", "有无票据", "票据号", "备注"]
    out = hk.new_path(out_dir / "差旅明细.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "差旅明细"
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = fill
    for i, r in enumerate(rows, 2):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
            elif j == 7:
                c.number_format = "#,##0.00"
    for j, w in enumerate([12, 8, 7, 8, 8, 9, 11, 9, 8, 14, 18], 1):
        ws.column_dimensions["ABCDEFGHIJK"[j - 1]].width = w
    ws.freeze_panes = "A2"
    wb.save(str(out))

    out2 = hk.new_path(out_dir / "差旅标准.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "标准"
    for j, h in enumerate(["城市级别", "职级", "住宿上限（元/晚）", "每日补助（元/天）"], 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = fill
    for i, ((lv, rk), (hot, al)) in enumerate(DEFAULT_STD.items(), 2):
        for j, v in enumerate((lv, rk, hot, al), 1):
            ws.cell(i, j, v)
    for col in "ABCD":
        ws.column_dimensions[col].width = 16
    ws = wb.create_sheet("城市级别")
    for j, h in enumerate(["城市", "城市级别"], 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = fill
    i = 2
    for lv, cs in (("一类", LEVEL1), ("二类", LEVEL2)):
        for c in cs:
            ws.cell(i, 1, c)
            ws.cell(i, 2, lv)
            i += 1
    ws.cell(i, 1, "其他")
    ws.cell(i, 2, "三类")
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 10
    wb.save(str(out2))

    print(f"已存：{out}")
    print(f"      {out2}（和内置默认标准一样，改数后用 --std 指定）")
    print(f"示例：4 人 4 段行程、{len(rows)} 行明细，故意留了这些问题，用来试 check：")
    print("  1. 王磊（经理）上海第 2 晚住宿 760 元，一类城市经理上限 600 元 → 住宿超标")
    print("  2. 张强两晚住宿用了同一个票据号 H2026110006 → 重复票据")
    print("  3. 李娜 西安住宿那两天，市内交通却记在成都 → 同天两城")
    print("  4. 张强杭州第 2 晚没有住宿记录 → 住宿不连续；打车 72 元没票 → 缺票")
    print("其余数据是正常的：赵敏是总监（按高管档核），李娜跑了成都、西安两个城市，补助按逐日所在城市算。")
    print(f"\n接着跑：check {out.name}　和　report {out.name}（加 --std {out2.name} 用自己的标准）")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读差旅明细和标准表、能写报销单 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    st = Std()
    print(f"内置标准：{len(st.levels)} 个城市级别 × {len(st.ranks)} 个职级；一类 {len(LEVEL1)} 城、二类 {len(LEVEL2)} 城，其余三类。")
    print("  例：一类·经理 住宿 %g 元/晚、补助 %g 元/天；要改就用 sample 造的差旅标准.xlsx 改数，再 --std 指定" %
          DEFAULT_STD[("一类", "经理")])
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="te.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    for name, hlp in (("report", "出差旅报销单 Excel 和超标说明"), ("check", "查超标、缺票、重复票据、同天两城、住宿不连续")):
        c = s.add_parser(name, help=hlp)
        c.add_argument("file")
        c.add_argument("--std", help="差旅标准表（不给就用内置默认标准）")
        c.add_argument("--sheet", help="Excel 里第几张表")
        if name == "report":
            c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("sample", help="造示例差旅明细和标准表，故意留了几处问题")
    c.add_argument("--out", help="存到哪个目录")
    return hk.run(p, {"report": cmd_report, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
