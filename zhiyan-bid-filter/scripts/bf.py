"""标讯净选：把采购平台导出的招标公告表，在本机去重、按地区 / 金额 / 行业 / 剩余天数 / 采购方式筛，
给每条公告打 0–100 的相关度分（A/B/C 级），出《精选标讯.xlsx》和《筛选说明.docx》。
全部本机处理，不联网、不调模型、不上传公告数据。"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import random
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

MONEY_CAP = 1_000_000.0   # 万元：单条预算超过 100 亿，基本是把「元」当「万元」填了
A_CUT, B_CUT = 75, 55     # 推荐等级分界

# 项目名去噪时可以从尾巴上剥掉的词（只在名字还够长时才剥）
NOISE_TAIL = ("二次招标", "重新招标", "再次招标", "二次采购", "重新采购", "废标重招",
              "补充公告", "更正公告", "变更公告", "第二次", "第二次招标", "第二次采购",
              "二次", "再次", "重新", "公告", "通知", "采购", "招标", "项目", "工程", "的")

# 没给 --industry 时的默认画像（信息化 / 软件 / 系统集成类乙方）
DEFAULT_INDUSTRY = ("软件开发", "系统集成", "信息化", "数字化", "智慧", "平台", "数据", "网络", "运维", "集成", "系统")

# 采购方式优先级
METHOD_POINTS = (("公开招标", 10), ("竞争性磋商", 8), ("邀请招标", 7),
                 ("竞争性谈判", 6), ("询价", 5), ("单一来源", 3))

ORDER = ("title", "buyer", "region", "budget", "deadline", "publish", "industry", "method", "url")

ALIAS = {
    "title": ("项目名称", "标讯标题", "标讯名称", "项目标题", "招标项目名称", "采购项目名称", "公告标题", "标的名称"),
    "buyer": ("采购单位", "招标人", "采购人", "招标单位", "建设单位", "采购机构", "发布单位", "采购主体"),
    "region": ("地区", "省份", "城市", "省市区", "所属地区", "行政区划", "区域", "所在地", "项目所在地"),
    "budget": ("预算金额", "项目预算", "采购预算", "预算", "控制价", "最高限价", "预算价", "拦标价"),
    "publish": ("发布时间", "发布日期", "公告日期", "公告时间", "发出时间"),
    "deadline": ("截止时间", "投标截止", "投标截止时间", "响应文件截止", "递交截止时间", "开标时间", "截止日期"),
    "industry": ("行业", "品目", "采购品目", "行业分类", "项目类别", "采购类别", "标的"),
    "method": ("采购方式", "招标方式", "采购类型", "交易方式"),
    "url": ("公告链接", "链接", "网址", "公告地址", "详情链接", "原文链接", "url"),
}

DISCLAIM = ("本清单只按表里的字段做整理和打分，不判断投标人资质是否符合；公告内容（预算、截止时间、资格要求）"
            "以采购平台和招标文件原文为准，递标前请逐条核对。")


# ---------- 数值、日期、文本 ----------

def fmt(x, nd=0):
    try:
        return f"{float(x):,.{nd}f}"
    except (TypeError, ValueError):
        return str(x)


def pct(x, nd=1):
    try:
        return f"{float(x) * 100:,.{nd}f}%"
    except (TypeError, ValueError):
        return str(x)


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    gap = max(0, n - dw(s))
    return (" " * gap + s) if right else (s + " " * gap)


def head_row(cols, widths):
    print("  ".join(pad(c, w) for c, w in zip(cols, widths)))
    print("  ".join("-" * w for w in widths))


def row_out(cells, widths, rights):
    print("  ".join(pad(c, w, r) for c, w, r in zip(cells, widths, rights)))


def cut(s, n):
    s = str(s)
    if dw(s) <= n:
        return s
    out = ""
    for ch in s:
        if dw(out + ch) > n - 1:
            break
        out += ch
    return out + "…"


def norm_header(s):
    t = unicodedata.normalize("NFKC", str(s or ""))
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    t = re.sub(r"[\s　*#※]+", "", t)
    return t.strip(":：")


def norm_name(s):
    """项目名去噪：全半角统一、小写、去标点空格，再剥掉「（二次招标）」这类尾巴。"""
    t = unicodedata.normalize("NFKC", str(s or "")).lower()
    t = re.sub(r"[\s　]+", "", t)
    t = re.sub(r"[^0-9a-z一-鿿]+", "", t)
    t = re.sub(r"^关于", "", t)
    for _ in range(6):
        before = t
        for w in sorted(NOISE_TAIL, key=len, reverse=True):
            if t.endswith(w) and len(t) - len(w) >= 4:
                t = t[: -len(w)]
                break
        if t == before:
            break
    return t


def norm_unit_hint(raw_header):
    t = unicodedata.normalize("NFKC", str(raw_header or ""))
    if "亿" in t:
        return "亿元"
    if "万元" in t or "万" in t:
        return "万元"
    if "元" in t:
        return "元"
    return None


NUM_RE = re.compile(r"\d+(?:\.\d+)?")


def parse_money(v, hint=None):
    """金额统一换算成万元。返回 (万元数或 None, 备注)。"""
    if v is None:
        return None, "为空"
    if isinstance(v, bool):
        return None, "为空"
    if isinstance(v, (int, float)):
        n = float(v)
        if n == 0:
            return None, "金额是 0"
        if n < 0:
            return None, "金额是负数"
        unit = hint or ("元" if n >= 10000 else "万元")
        return round(n / 10000.0 if unit == "元" else n, 4), ""
    s = str(v).strip()
    if not s or s in ("-", "—", "–", "/"):
        return None, "为空"
    t = unicodedata.normalize("NFKC", s)
    t = re.sub(r"[（(][^）)]*[）)]", "", t)          # 去掉括号里的备注
    t = t.replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
    unit = None
    if "亿" in t:
        unit = "亿元"
    elif "万" in t:
        unit = "万元"
    elif "元" in t:
        unit = "元"
    rng = re.search(r"(\d+(?:\.\d+)?)\s*[—–~～\-至到]\s*(\d+(?:\.\d+)?)", t)
    note = ""
    if rng:
        n = max(float(rng.group(1)), float(rng.group(2)))
        note = f"区间取上限（原值 {s}）"
    else:
        nums = NUM_RE.findall(t)
        if not nums:
            return None, "认不出来"
        n = float(nums[0])
        if "负" in t or re.search(r"[-−]\s*\d", t):
            n = -n
    if n < 0:
        return None, "金额是负数"
    if n == 0:
        return None, "金额是 0"
    unit = unit or hint
    if unit == "亿元":
        val = n * 10000.0
    elif unit == "元":
        val = n / 10000.0
    elif unit == "万元":
        val = n
    else:
        val = n if n < 10000 else n / 10000.0   # 裸数字：一万以下按万元，以上按元
        note = (note + "；" if note else "") + ("没写单位，按万元读" if n < 10000 else "没写单位，按元读")
    return round(val, 4), note


DATE_RE = re.compile(r"(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})")


def parse_date(v):
    """各种写法的日期 → date；认不出来返回 None。"""
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        n = int(v)
        if 19000101 <= n <= 22001231:
            try:
                return dt.date(n // 10000, n // 100 % 100, n % 100)
            except ValueError:
                return None
        if 20000 <= n <= 80000:                 # Excel 日期序列号
            return dt.date(1899, 12, 30) + dt.timedelta(days=n)
        return None
    s = unicodedata.normalize("NFKC", str(v)).strip()
    if not s:
        return None
    m = DATE_RE.search(s)
    if m:
        try:
            return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})", s)
    if m:
        try:
            return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None


def split_list(s):
    return [x.strip() for x in re.split(r"[,，、;；\s]+", str(s or "")) if x.strip()]


# ---------- 读表 ----------

def read_sheets(f):
    """返回 [(工作表名, 二维列表)]；.xlsx 读所有工作表，.csv 只有一个。"""
    if f.suffix.lower() == ".csv":
        text = hk.read_text(f)
        return [("CSV", [list(r) for r in csv.reader(io.StringIO(text))])]
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx 和 .csv")
    try:
        return [(ws.title, [list(r) for r in ws.iter_rows(values_only=True)]) for ws in wb.worksheets]
    finally:
        wb.close()


def find_cols(cells):
    hit = {}
    for j, raw in enumerate(cells):
        c = norm_header(raw)
        if not c:
            continue
        for key in ORDER:
            if key in hit:
                continue
            for alias in ALIAS[key]:
                if c == alias or c.startswith(alias):
                    hit[key] = (j, str(raw))
                    break
    return hit


def find_header(table):
    """在前 15 行里找表头：必须有「项目名称/标讯标题」，且认出至少 3 列。"""
    best, best_n = None, 0
    for i, row in enumerate(table[:15]):
        hit = find_cols(row)
        n = len(hit)
        if "title" in hit and n >= 2 and n > best_n:
            best, best_n = (i, hit), n
    return best if best else (None, {})


def read_bids(f):
    """读公告表，返回 {file, sheet, header_row, cols, unit, rows}。"""
    sheets = read_sheets(f)
    for name, table in sheets:
        hrow, cols = find_header(table)
        if hrow is None:
            continue
        unit = norm_unit_hint(cols["budget"][1]) if "budget" in cols else None
        rows = []
        for ri, r in enumerate(table[hrow + 1:], start=hrow + 2):
            if not any(v not in (None, "") for v in r):
                continue

            def g(key):
                j = cols.get(key, (None,))[0]
                return r[j] if j is not None and j < len(r) else None

            title = str(g("title") or "").strip()
            buyer = str(g("buyer") or "").strip()
            region = str(g("region") or "").strip()
            industry = str(g("industry") or "").strip()
            method = str(g("method") or "").strip()
            url = str(g("url") or "").strip()
            budget_raw = g("budget")
            budget, bnote = parse_money(budget_raw, unit)
            pub_raw, dl_raw = g("publish"), g("deadline")
            publish, deadline = parse_date(pub_raw), parse_date(dl_raw)
            rows.append({
                "row_no": ri, "title": title, "buyer": buyer, "region": region,
                "industry": industry, "method": method, "url": url,
                "budget": budget, "budget_raw": budget_raw, "budget_note": bnote,
                "publish": publish, "publish_raw": pub_raw,
                "deadline": deadline, "deadline_raw": dl_raw,
            })
        return {"file": f.name, "sheet": name, "header_row": hrow + 1, "cols": cols,
                "unit": unit, "rows": rows}
    raise hk.UserError(f"{f.name} 里没认出「项目名称 / 标讯标题」这一列：表头写「项目名称」「采购单位」"
                       f"「预算金额」「截止时间」就行，括号里的单位会自动忽略")


# ---------- 去重、筛选、打分 ----------

def same_budget(a, b):
    if a is None and b is None:
        return True
    if a is None or b is None:
        return False
    hi = max(abs(a), abs(b))
    return hi == 0 or abs(a - b) / hi <= 0.01


def dup_reason(item, kept):
    """返回 (被谁重复, 类型, 依据) 或 None。"""
    t, bt = item["title"].strip(), item["buyer"].strip()
    n = item["norm"]
    for k in kept:
        if not n or n != k["norm"]:
            continue
        if same_budget(item["budget"], k["budget"]):
            same_raw = t == k["title"].strip() and bt == k["buyer"].strip()
            basis = f"项目名去标点空格后一样（{n}）"
            if item["budget"] is not None and k["budget"] is not None:
                basis += f"，预算差 {pct(abs(item['budget'] - k['budget']) / max(item['budget'], k['budget']), 2)}（<1%）"
            else:
                basis += "，两边预算都没填"
            return k, ("完全相同" if same_raw else "同项目改名"), basis
        # 规则一：项目名 + 采购单位 + 预算 完全相同（金额要一模一样，不是差 1% 以内）
        if t == k["title"].strip() and bt == k["buyer"].strip() and item["budget"] == k["budget"]:
            return k, "完全相同", "项目名 + 采购单位 + 预算完全相同"
    return None


def prepare(rows, today):
    for r in rows:
        r["norm"] = norm_name(r["title"])
        if r["deadline"] is None:
            r["remaining"] = None
        else:
            r["remaining"] = (r["deadline"] - today).days
    return rows


def countdown(r):
    d = r["remaining"]
    if d is None:
        return "截止待确认"
    if d > 0:
        return f"剩 {d} 天" + ("（急）" if d <= 3 else "")
    if d == 0:
        return "今天截止（急）"
    return f"已截止 {-d} 天"


def build_ctx(a):
    return {
        "regions": split_list(a.region),
        "industries": split_list(a.industry),
        "min": a.min_,
        "max": a.max_,
        "days": a.deadline_days,
        "method": (a.method or "").strip(),
    }


def score_item(b, ctx):
    s, why = 0, []

    inds = ctx["industries"] or list(DEFAULT_INDUSTRY)
    main = inds[0]
    text = (b["industry"] + " " + b["title"] + " " + b["buyer"]).lower()
    hits = [k for k in inds if k.lower() in text]
    if main.lower() in text:
        s += 40
        why.append(f"行业命中主词「{main}」")
    elif hits:
        s += 28
        why.append("行业沾边：" + "、".join(hits[:3]))
    else:
        why.append("行业不沾边")

    reg_text = b["region"] + " " + b["title"]
    if ctx["regions"]:
        hit = [r for r in ctx["regions"] if r in reg_text]
        if hit:
            s += 20
            why.append("地区命中：" + "、".join(hit[:2]))
        else:
            why.append("地区没命中")
    else:
        s += 12
        why.append("没设地区条件（中性 12）")

    v = b["budget"]
    if v is None:
        s += 6
        why.append("金额待确认（按 6 分）")
    elif ctx["min"] is None and ctx["max"] is None:
        if 100 <= v <= 1000:
            s += 20
            why.append(f"预算 {fmt(v)} 万在常规区间 100–1000 万")
        else:
            s += 8
            why.append(f"预算 {fmt(v)} 万不在常规区间 100–1000 万")
    else:
        lo = ctx["min"] if ctx["min"] is not None else 0.0
        hi = ctx["max"] if ctx["max"] is not None else float("inf")
        if lo <= v <= hi:
            s += 20
            why.append(f"预算 {fmt(v)} 万在设定区间内")
        else:
            s += 8
            why.append(f"预算 {fmt(v)} 万超出设定区间")

    d = b["remaining"]
    if d is None:
        s += 4
        why.append("截止时间待确认")
    elif d >= 15:
        s += 10
        why.append(f"还剩 {d} 天，时间充足")
    elif d >= 8:
        s += 7
        why.append(f"还剩 {d} 天")
    elif d >= 3:
        s += 4
        why.append(f"只剩 {d} 天，要抓紧")
    elif d >= 1:
        s += 1
        why.append(f"只剩 {d} 天，很紧")
    else:
        why.append("今天截止或已过期")

    pts, label = 4, "采购方式没标（中性 4）"
    for name, p in METHOD_POINTS:
        if name in b["method"]:
            pts, label = p, f"采购方式：{name}"
            break
    s += pts
    why.append(label)

    level = "A" if s >= A_CUT else ("B" if s >= B_CUT else "C")
    return s, level, "；".join(why)


def apply_filters(data, a, today):
    rows = prepare(data["rows"], today)
    kept, dups = [], []
    for r in rows:
        d = dup_reason(r, kept) if r["norm"] else None
        if d:
            k, typ, basis = d
            dups.append({"dup": r, "keep": k, "type": typ, "basis": basis})
            continue
        kept.append(r)

    ctx = build_ctx(a)
    selected, dropped = [], []
    for r in kept:
        reason = why = ""
        if not r["title"]:
            reason, why = "缺项目名称", "项目名称是空的，认不出投什么"
        elif r["remaining"] is not None and r["remaining"] < 0 and not a.keep_expired:
            reason, why = "已过截止时间", f"截止 {r['deadline'].isoformat()}，已过 {-r['remaining']} 天"
        elif ctx["days"] is not None and r["remaining"] is not None and r["remaining"] < ctx["days"]:
            reason, why = "剩余天数不够", f"只剩 {r['remaining']} 天，要求至少 {ctx['days']} 天"
        elif ctx["regions"]:
            txt = r["region"] + " " + r["title"]
            if not any(x in txt for x in ctx["regions"]):
                reason, why = "地区不符", f"地区「{r['region'] or '未填'}」不在 {'、'.join(ctx['regions'])}"
        if not reason and (ctx["min"] is not None or ctx["max"] is not None) and r["budget"] is not None:
            lo = ctx["min"] if ctx["min"] is not None else 0.0
            hi = ctx["max"] if ctx["max"] is not None else float("inf")
            if not (lo <= r["budget"] <= hi):
                reason = "金额不在区间"
                why = f"预算 {fmt(r['budget'])} 万不在 {fmt(lo)}–{fmt(hi) if hi != float('inf') else '不限'} 万"
        if not reason and ctx["industries"]:
            txt = (r["industry"] + " " + r["title"] + " " + r["buyer"]).lower()
            if not any(k.lower() in txt for k in ctx["industries"]):
                reason, why = "行业不符", f"行业「{r['industry'] or '未填'}」不沾 {'、'.join(ctx['industries'])}"
        if not reason and ctx["method"]:
            if ctx["method"] not in r["method"]:
                reason, why = "采购方式不符", f"采购方式「{r['method'] or '未填'}」不是「{ctx['method']}」"

        if reason:
            r["drop_reason"], r["drop_why"] = reason, why
            dropped.append(r)
        else:
            s, level, why_score = score_item(r, ctx)
            r["score"], r["level"], r["reason"] = s, level, why_score
            r["note"] = "；".join(x for x in (
                "金额待确认" if r["budget"] is None else "",
                "截止待确认" if r["deadline"] is None else "",
                "已过截止（按要求保留）" if (r["remaining"] is not None and r["remaining"] < 0) else "",
            ) if x)
            selected.append(r)

    selected.sort(key=lambda r: (-r["score"], r["remaining"] if r["remaining"] is not None else 10 ** 6,
                                 r["title"]))
    for i, r in enumerate(selected, 1):
        r["rank"] = i
    return {"ctx": ctx, "selected": selected, "dropped": dropped, "dups": dups,
            "read": len(rows), "dedup_left": len(kept)}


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


def criteria_rows(res, a):
    """筛选口径表：步骤 / 条件 / 筛掉 / 剩余。"""
    ctx = res["ctx"]
    drops = {}
    for r in res["dropped"]:
        drops[r["drop_reason"]] = drops.get(r["drop_reason"], 0) + 1
    n0 = res["read"]
    n1 = res["dedup_left"]
    rows, left = [], n0
    rows.append(["① 读入", res["file"], "—", f"{n0} 条"])
    rows.append(["② 去重", "项目名 + 采购单位 + 预算完全相同；项目名去标点空格后相同且金额差 <1%",
                 f"{len(res['dups'])} 条", f"{n1} 条"])
    left = n1
    for label, key in (("③ 缺项目名称", "缺项目名称"),
                       ("④ 已过截止", "已过截止时间"),
                       ("⑤ 剩余天数", "剩余天数不够"),
                       ("⑥ 地区", "地区不符"),
                       ("⑦ 金额", "金额不在区间"),
                       ("⑧ 行业", "行业不符"),
                       ("⑨ 采购方式", "采购方式不符")):
        c = drops.get(key, 0)
        left -= c
        rows.append([label, _cond_text(key, ctx, a), f"{c} 条", f"{left} 条"])
    return rows


def _cond_text(key, ctx, a):
    if key == "缺项目名称":
        return "项目名称一列是空的"
    if key == "已过截止时间":
        return "默认去掉已过截止的" + ("（已用 --keep-expired 保留）" if a.keep_expired else "")
    if key == "剩余天数不够":
        return f"至少还剩 {ctx['days']} 天" if ctx["days"] is not None else "没设（不筛）"
    if key == "地区不符":
        return "、".join(ctx["regions"]) if ctx["regions"] else "没设（不筛）"
    if key == "金额不在区间":
        if ctx["min"] is None and ctx["max"] is None:
            return "没设（不筛）"
        lo = fmt(ctx["min"]) if ctx["min"] is not None else "不限"
        hi = fmt(ctx["max"]) if ctx["max"] is not None else "不限"
        return f"{lo} – {hi} 万元（金额待确认的不参与、保留）"
    if key == "行业不符":
        return "、".join(ctx["industries"]) if ctx["industries"] else "没设（不筛）"
    if key == "采购方式不符":
        return ctx["method"] or "没设（不筛）"
    return ""


def docx_note(out, res, a, today):
    d = Doc()
    ctx = res["ctx"]
    sel, drop, dups = res["selected"], res["dropped"], res["dups"]
    d.p("标讯筛选说明", 20, "黑体", True, center=True, after=2)
    d.p(f"来源：{res['file']}　｜　读入 {res['read']} 条　｜　去重 {len(dups)} 条　｜　"
        f"精选 {len(sel)} 条　｜　本机处理，不联网、不上传", 9.5, color=(110, 110, 110), center=True, after=10)

    d.h("一、筛选口径")
    d.p(f"日期统一按 {today.isoformat()} 算剩余天数；金额统一换算成万元比较（写了「元」的自动除以 10000，"
        f"写了「亿」的乘 10000，没写单位的一万以下按万元、一万以上按元）。表头按「项目名称、采购单位、"
        f"地区、预算金额、发布时间、截止时间、行业、采购方式、公告链接」自动识别，括号里的单位会忽略。", after=4)
    rows = criteria_rows(res, a)
    d.table(["步骤", "条件", "筛掉", "剩余"], rows, [2.8, 9.0, 2.2, 2.2], 9)
    d.hint("每一步只按第一个不满足的条件记一次，所以各步「筛掉」加起来正好是总数；去重记录见 Excel「去重记录」页。")

    d.h("二、打分口径（0–100 分，A / B / C）")
    d.table(["维度", "分值", "给分规则"], [
        ["行业相关", "40", "命中主词（--industry 第一个；没给时用默认画像「软件开发」）40 分；"
                          "只命中其他行业词 28 分；都不沾 0 分"],
        ["地区", "20", "命中 --region 里任意一个 20 分；没设地区条件时给中性 12 分"],
        ["金额", "20", "在 --min–--max 区间内 20 分；没设区间时 100–1000 万 20 分、其他 8 分；金额待确认 6 分"],
        ["剩余时间", "10", "剩 ≥15 天 10 分；8–14 天 7 分；3–7 天 4 分；1–2 天 1 分；今天截止 0 分；截止待确认 4 分"],
        ["采购方式", "10", "公开招标 10；竞争性磋商 8；邀请招标 7；竞争性谈判 6；询价 5；单一来源 3；没标 4"],
    ], [2.6, 1.8, 11.8], 9)
    d.p("等级：A ≥ 75 分（优先投）、B ≥ 55 分（看资质和产能再定）、C < 55 分（备选或放弃）。", 10, bold=True)

    d.h("三、这次筛出来多少")
    cnt = {k: sum(1 for r in sel if r["level"] == k) for k in ("A", "B", "C")}
    amt = {k: sum((r["budget"] or 0) for r in sel if r["level"] == k) for k in ("A", "B", "C")}
    d.table(["等级", "条数", "预算合计（万元）", "怎么用"], [
        ["A", f"{cnt['A']} 条", fmt(amt["A"]), "优先投：先约业主、备齐资格和业绩材料"],
        ["B", f"{cnt['B']} 条", fmt(amt["B"]), "看资质、看产能，挑 2–3 个报"],
        ["C", f"{cnt['C']} 条", fmt(amt["C"]), "备选；除非有把握否则不投"],
    ], [2.0, 2.4, 4.4, 7.4], 9.5)
    d.p(f"去重 {len(dups)} 条，条件筛掉 {len(drop)} 条，最后精选 {len(sel)} 条"
        f"（读入 {res['read']} 条）。", after=4)

    top = sel[:5]
    if top:
        d.p("分数最高的几条：", bold=True, after=3)
        d.table(["排名", "分数", "项目名称", "地区", "预算（万元）", "剩余"], [
            [r["rank"], r["score"], cut(r["title"], 30), r["region"], fmt(r["budget"]) if r["budget"] is not None else "待确认",
             r["remaining"] if r["remaining"] is not None else "待确认"] for r in top
        ], [1.2, 1.2, 7.4, 2.8, 2.2, 1.4], 8.5)
    else:
        d.p("这次没有符合条件的公告：要么条件太紧，要么表里确实没有对口的。", color=(176, 32, 32))

    d.h("四、下一步建议")
    tips = [
        "1. 先看 A 级：按分数从上往下打，A 级里挑 2–3 个最对口的，当天就去看平台原文和招标文件。",
        "2. 剩余天数比分数更要紧：剩 3 天以内的公告，材料来不及就别勉强；资格预审、保证金、业绩证明都要时间。",
        "3. 金额待确认的先打电话：「金额待确认」的公告不参与金额筛选但留在了清单里，先问清预算和控制价再决定投不投。",
        "4. 同一条公告只投一次：去重挑出的是同一项目的重复/改名公告，报名用其中一条就行，别重复买标书。",
        "5. 公告原文为准：本表只按导出字段整理，预算、截止时间、资格要求在平台上可能已更正（补充/更正公告），递标前逐条核对。",
        "6. 没上榜的别急着删：把 --region、--min、--max 放宽一档再跑一次，很多项目是金额或地区卡掉的。",
    ]
    for t in tips:
        d.p(t, after=3)

    if dups:
        d.p("这次的重复公告：", bold=True, before=6, after=2)
        d.table(["类型", "留下的", "重复的", "判定依据"], [
            [x["type"], cut(x["keep"]["title"], 22), cut(x["dup"]["title"], 22), cut(x["basis"], 40)]
            for x in dups[:8]
        ], [2.4, 5.4, 5.4, 3.0], 8.5)

    d.h("五、口径与免责")
    d.p(f"筛选日期：{today.isoformat()}。本清单只按表里的字段做整理和打分，不判断投标人资质是否符合；"
        f"公告内容（预算、截止时间、资格要求）以采购平台和招标文件原文为准。", after=3)
    d.p("全部在本机算：不联网、不上传公告数据、不调用模型。", 10, color=(120, 120, 120))
    d.save(out)


# ---------- Excel ----------

def write_xlsx(out, res, a, today):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    sel, drop, dups, ctx = res["selected"], res["dropped"], res["dups"], res["ctx"]
    wb = Workbook()

    ws = wb.active
    ws.title = "精选清单"
    ws["A1"] = f"精选标讯（{len(sel)} 条，按相关度排序）"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = (f"来源 {res['file']}｜读入 {res['read']} 条，去重 {len(dups)} 条，筛掉 {len(drop)} 条｜"
                f"按 {today.isoformat()} 算剩余天数｜本机处理，不联网")
    ws["A2"].font = Font(size=9, color="787878")
    head = ["排名", "分数", "等级", "项目名称", "采购单位", "地区", "行业", "预算（万元）", "发布时间",
            "截止时间", "剩余天数", "倒计时", "采购方式", "命中理由", "备注", "公告链接"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[3].height = 30
    fill = {"A": "C6EFCE", "B": "FFF2CC", "C": "EDEDED"}
    for i, r in enumerate(sel, 4):
        vals = [r["rank"], r["score"], r["level"], r["title"], r["buyer"], r["region"], r["industry"],
                r["budget"] if r["budget"] is not None else "金额待确认",
                r["publish"].isoformat() if r["publish"] else "",
                r["deadline"].isoformat() if r["deadline"] else "截止待确认",
                r["remaining"] if r["remaining"] is not None else "待确认",
                countdown(r), r["method"], r["reason"], r.get("note", ""), r["url"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=j in (4, 5, 14))
            if j == 8 and r["budget"] is not None:
                c.number_format = "#,##0.00"
        c = ws.cell(i, 3)
        c.fill = PatternFill("solid", fgColor=fill[r["level"]])
        c.alignment = Alignment(horizontal="center", vertical="top")
        c.font = Font(bold=True)
        if r["budget"] is None:
            ws.cell(i, 8).font = Font(color="C55A11")
        if r["remaining"] is not None and r["remaining"] <= 3:
            ws.cell(i, 11).font = Font(color="C00000", bold=True)
    widths = [6, 6, 6, 42, 22, 16, 12, 13, 12, 12, 9, 16, 12, 46, 18, 34]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"
    if not sel:
        ws.cell(4, 4, "这次没有符合条件的公告：把地区、金额、行业放宽一档再跑，或者去掉 --min / --max 试试。")
        ws.cell(4, 4).font = Font(color="C00000", bold=True)

    ws2 = wb.create_sheet("筛掉统计")
    ws2["A1"] = "被筛掉的原因统计"
    ws2["A1"].font = Font(bold=True, size=12)
    h2 = ["筛掉原因", "条数", "占比", "说明"]
    for j, h in enumerate(h2, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FCE4D6")
        c.alignment = Alignment(horizontal="center")
    order = ["重复公告", "缺项目名称", "已过截止时间", "剩余天数不够", "地区不符",
             "金额不在区间", "行业不符", "采购方式不符"]
    counts = {}
    for r in drop:
        counts[r["drop_reason"]] = counts.get(r["drop_reason"], 0) + 1
    counts["重复公告"] = len(dups)
    n = res["read"]
    reasons = {"重复公告": "同一条公告导出了两次，或者是同一项目改名后重发",
               "缺项目名称": "项目名称一列是空的，认不出投什么",
               "已过截止时间": "截止时间已经过了（默认筛掉，--keep-expired 可留）",
               "剩余天数不够": "剩余天数少于 --deadline-days",
               "地区不符": "地区不在 --region 里",
               "金额不在区间": "预算不在 --min–--max 里（金额待确认的不参与，保留）",
               "行业不符": "行业和标题都不沾 --industry",
               "采购方式不符": "采购方式不是 --method"}
    for i, k in enumerate(order, 4):
        c = ws2.cell(i, 1, k)
        c2 = ws2.cell(i, 2, counts.get(k, 0))
        ws2.cell(i, 3, counts.get(k, 0) / n if n else 0).number_format = "0.0%"
        ws2.cell(i, 4, reasons[k]).alignment = Alignment(wrap_text=True)
    r2 = 4 + len(order)
    ws2.cell(r2, 1, "合计").font = Font(bold=True)
    ws2.cell(r2, 2, sum(counts.get(k, 0) for k in order)).font = Font(bold=True)
    ws2.cell(r2 + 2, 1, f"读入 {n} 条 → 精选 {len(sel)} 条").font = Font(bold=True)
    for j, w in enumerate([20, 10, 8, 62], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("筛掉明细")
    h3 = ["序号", "项目名称", "采购单位", "地区", "预算（万元）", "截止时间", "筛掉原因", "说明"]
    for j, h in enumerate(h3, 1):
        c = ws3.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FCE4D6")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, r in enumerate(drop, 2):
        vals = [i - 1, r["title"], r["buyer"], r["region"],
                r["budget"] if r["budget"] is not None else "待确认",
                r["deadline"].isoformat() if r["deadline"] else "", r["drop_reason"], r["drop_why"]]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=j in (2, 8))
            if j == 5 and r["budget"] is not None:
                c.number_format = "#,##0.00"
    for j, w in enumerate([6, 40, 22, 16, 13, 12, 16, 44], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    ws3.freeze_panes = "A2"

    ws4 = wb.create_sheet("去重记录")
    h4 = ["序号", "重复类型", "留下的公告", "重复的公告", "留下行号", "重复行号", "判定依据", "预算对比"]
    for j, h in enumerate(h4, 1):
        c = ws4.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="E2EFDA")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, x in enumerate(dups, 2):
        kb, db = x["keep"]["budget"], x["dup"]["budget"]
        cmp_ = "都未填" if (kb is None and db is None) else f"{fmt(kb) if kb is not None else '待确认'} vs {fmt(db) if db is not None else '待确认'}"
        vals = [i - 1, x["type"], x["keep"]["title"], x["dup"]["title"], x["keep"]["row_no"],
                x["dup"]["row_no"], x["basis"], cmp_]
        for j, v in enumerate(vals, 1):
            c = ws4.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=j in (3, 4, 7))
    for j, w in enumerate([6, 14, 40, 40, 10, 10, 40, 20], 1):
        ws4.column_dimensions[get_column_letter(j)].width = w
    ws4.freeze_panes = "A2"

    ws5 = wb.create_sheet("筛选口径")
    ws5["A1"] = "这次的筛选条件和打分口径"
    ws5["A1"].font = Font(bold=True, size=12)
    ws5["A3"] = "条件"
    ws5["B3"] = "设置"
    for c in (ws5["A3"], ws5["B3"]):
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
    conds = [
        ("地区", "、".join(ctx["regions"]) if ctx["regions"] else "没设"),
        ("金额区间（万元）", f"{fmt(ctx['min']) if ctx['min'] is not None else '不限'} – "
                            f"{fmt(ctx['max']) if ctx['max'] is not None else '不限'}"),
        ("行业关键词", "、".join(ctx["industries"]) if ctx["industries"] else "没设（打分用默认画像）"),
        ("至少剩余天数", f"{ctx['days']} 天" if ctx["days"] is not None else "没设"),
        ("采购方式", ctx["method"] or "没设"),
        ("已过截止的公告", "保留（--keep-expired）" if a.keep_expired else "筛掉"),
        ("筛选日期", today.isoformat()),
    ]
    for i, (k, v) in enumerate(conds, 4):
        ws5.cell(i, 1, k)
        ws5.cell(i, 2, v)
    base = 4 + len(conds) + 1
    ws5.cell(base, 1, "打分（0–100，A ≥ 75、B ≥ 55、C < 55）").font = Font(bold=True)
    score_rows = [
        ("行业相关", "40", "主词命中 40；其他行业词 28；不沾 0"),
        ("地区", "20", "命中 --region 20；没设条件中性 12"),
        ("金额", "20", "区间内 20；没设区间时 100–1000 万 20、其他 8；待确认 6"),
        ("剩余时间", "10", "≥15 天 10；8–14 天 7；3–7 天 4；1–2 天 1；今天截止 0；待确认 4"),
        ("采购方式", "10", "公开招标 10；竞争性磋商 8；邀请招标 7；竞争性谈判 6；询价 5；单一来源 3；没标 4"),
    ]
    for j, h in enumerate(("维度", "分值", "规则"), 1):
        c = ws5.cell(base + 1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
    for i, row in enumerate(score_rows, base + 2):
        for j, v in enumerate(row, 1):
            ws5.cell(i, j, v)
    ws5.column_dimensions["A"].width = 20
    ws5.column_dimensions["B"].width = 30
    ws5.column_dimensions["C"].width = 76
    wb.save(str(out))


# ---------- 命令 ----------

def cmd_filter(a):
    today = a.today or dt.date.today()
    f = hk.need_file(a.file, ".xlsx", ".csv")
    if a.min_ is not None and a.min_ < 0:
        raise hk.UserError(f"--min 不能是负数（现在是 {a.min_}）")
    if a.max_ is not None and a.max_ < 0:
        raise hk.UserError(f"--max 不能是负数（现在是 {a.max_}）")
    if a.min_ is not None and a.max_ is not None and a.min_ > a.max_:
        raise hk.UserError(f"金额区间反了：--min {fmt(a.min_)} 大于 --max {fmt(a.max_)}；"
                           f"--min 是最低预算、--max 是最高预算（都按万元）")
    if a.deadline_days is not None and a.deadline_days < 0:
        raise hk.UserError(f"--deadline-days 不能是负数（现在是 {a.deadline_days}）")

    data = read_bids(f)
    if not data["rows"]:
        raise hk.UserError(f"{f.name} 里只有表头、没有数据行：先确认导出的是公告列表，不是空模板")
    res = apply_filters(data, a, today)
    res["file"] = data["file"]

    sel, drop, dups, ctx = res["selected"], res["dropped"], res["dups"], res["ctx"]
    print(f"标讯净选｜读入 {res['read']} 条 → 去重 {len(dups)} 条 → 筛掉 {len(drop)} 条 → 精选 {len(sel)} 条"
          f"（A {sum(1 for r in sel if r['level'] == 'A')} / B {sum(1 for r in sel if r['level'] == 'B')} /"
          f" C {sum(1 for r in sel if r['level'] == 'C')}）")

    print("\n【筛选条件】")
    print(f"  地区：{'、'.join(ctx['regions']) if ctx['regions'] else '没设'}")
    print(f"  金额：{fmt(ctx['min']) if ctx['min'] is not None else '不限'} – "
          f"{fmt(ctx['max']) if ctx['max'] is not None else '不限'} 万元")
    print(f"  行业：{'、'.join(ctx['industries']) if ctx['industries'] else '没设（打分用默认画像）'}")
    print(f"  至少剩余：{str(ctx['days']) + ' 天' if ctx['days'] is not None else '没设'}")
    print(f"  采购方式：{ctx['method'] or '没设'}")
    print(f"  日期按 {today.isoformat()} 算；已过截止的{'保留' if a.keep_expired else '筛掉'}")

    counts = {}
    for r in drop:
        counts[r["drop_reason"]] = counts.get(r["drop_reason"], 0) + 1
    if counts or dups:
        print("\n【筛掉的原因】")
        if dups:
            print(f"  重复公告        {len(dups):>3} 条")
        for k, v in sorted(counts.items(), key=lambda x: -x[1]):
            print(f"  {pad(k, 14)}{v:>3} 条")

    if sel:
        print("\n【精选清单】")
        widths = [5, 5, 3, 34, 18, 13, 9, 12]
        head_row(["#", "分数", "级", "项目名称", "采购单位", "地区", "预算万", "剩余"], widths)
        show = sel[:15]
        for r in show:
            row_out([str(r["rank"]), str(r["score"]), r["level"], cut(r["title"], 34),
                     cut(r["buyer"], 18), cut(r["region"], 13),
                     fmt(r["budget"]) if r["budget"] is not None else "待确认",
                     str(r["remaining"]) + " 天" if r["remaining"] is not None else "待确认"],
                    widths, [1, 1, 0, 0, 0, 0, 1, 1])
        if len(sel) > len(show):
            print(f"  （还有 {len(sel) - len(show)} 条，全在 Excel 里）")
        a_n = sum(1 for r in sel if r["level"] == "A")
        if a_n:
            print(f"\n  A 级 {a_n} 条，建议先投：")
            for r in [x for x in sel if x["level"] == "A"][:5]:
                print(f"    · {cut(r['title'], 40)}｜{r['region']}｜{fmt(r['budget']) if r['budget'] is not None else '金额待确认'} 万"
                      f"｜{countdown(r)}")
        wait = [r for r in sel if r["budget"] is None]
        if wait:
            print(f"\n  金额待确认 {len(wait)} 条（不算金额区间、保留在清单里）：")
            for r in wait[:5]:
                print(f"    · {cut(r['title'], 40)}｜{r['region']}｜{countdown(r)}")
    else:
        print("\n【精选清单】这次没有符合条件的公告。")
        print("  建议：把 --region / --min / --max / --industry 放宽一档再跑；也可以先去掉 --deadline-days 看看。")

    d = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_x = hk.new_path(d / "精选标讯.xlsx")
    out_d = hk.new_path(d / "筛选说明.docx")
    write_xlsx(out_x, res, a, today)
    docx_note(out_d, res, a, today)
    print(f"\n已存：{out_x}")
    print(f"已存：{out_d}")
    return 0


def cmd_check(a):
    if not a.file:
        return self_test()
    f = hk.need_file(a.file, ".xlsx", ".csv")
    today = a.today or dt.date.today()
    data = read_bids(f)
    rows = prepare(data["rows"], today)

    print(f"检查 {f.name}：读到 {len(rows)} 条公告，表头在第 {data['header_row']} 行（工作表「{data['sheet']}」）")
    names = {"title": "项目名称", "buyer": "采购单位", "region": "地区", "budget": "预算金额",
             "publish": "发布时间", "deadline": "截止时间", "industry": "行业", "method": "采购方式", "url": "公告链接"}
    got = "、".join(f"{names[k]}" for k in ORDER if k in data["cols"])
    miss = [names[k] for k in ORDER if k not in data["cols"]]
    print(f"  · 认出的列：{got}" + ("；没认出：" + "、".join(miss) if miss else ""))
    if "budget" in data["cols"] and data["unit"]:
        print(f"  · 预算列按「{data['unit']}」读（列名里带的单位）；单元格里写了「万元/元/亿」的以写的为准")
    print()

    bad = warn = ok = 0
    seen = {}
    for r in rows:
        tag, msg = None, []
        if not r["title"]:
            tag = "✘"
            msg.append("项目名称是空的，这条没法筛")
        if r["publish"] and r["deadline"] and r["deadline"] < r["publish"]:
            tag = "✘"
            msg.append(f"截止 {r['deadline']} 早于发布 {r['publish']}，日期写反了或导错了")
        if r["budget"] is None:
            tag = tag or "⚠"
            msg.append("预算金额" + ("是空的" if not str(r["budget_raw"] or "").strip()
                                    else f"没法用（{r['budget_raw']}：{r['budget_note']}）")
                       + "，会标「金额待确认」")
        elif r["budget"] > MONEY_CAP:
            tag = tag or "⚠"
            msg.append(f"预算 {fmt(r['budget'])} 万超过 100 亿，像是把「元」当「万元」填了")
        if r["deadline"] is None:
            tag = tag or "⚠"
            msg.append("截止时间是空的或认不出来，剩余天数按「待确认」处理")
        elif r["remaining"] is not None and r["remaining"] < 0:
            tag = tag or "⚠"
            msg.append(f"已过截止（{-(r['remaining'])} 天前），默认会筛掉")
        if not r["buyer"]:
            tag = tag or "⚠"
            msg.append("采购单位是空的")
        if not r["region"]:
            tag = tag or "⚠"
            msg.append("地区是空的，按地区筛会漏掉")
        key = r["norm"]
        if key and key in seen:
            tag = tag or "⚠"
            msg.append(f"和第 {seen[key]} 行重复（项目名去噪后一样）")
        elif key:
            seen[key] = r["row_no"]
        if r["budget_note"] and "按元读" in r["budget_note"]:
            tag = tag or "⚠"
            msg.append(f"预算没写单位：{fmt(r['budget'])} 万（{r['budget_note']}）")

        if tag == "✘":
            bad += 1
            print(f"  ✘ 第 {r['row_no']} 行：{'；'.join(msg)}")
        elif tag == "⚠":
            warn += 1
            print(f"  ⚠ 第 {r['row_no']} 行：{'；'.join(msg)}")
        else:
            ok += 1
    if ok:
        print(f"  · 其余 {ok} 条没问题：项目名称、预算、日期、单位、地区都齐全")

    print(f"\n合计：{len(rows)} 条公告，✘ {bad} 条、⚠ {warn} 条、· {ok} 条正常。")
    if not rows:
        print("结论：表里只有表头，没有数据行——先确认导出的是公告列表。")
        return 2
    if bad:
        print("结论：先改 ✘ 的行（名称、日期），再跑 filter；⚠ 的行能处理，跑的时候会标出来。")
        return 2
    print("结论：可以跑 filter。")
    return 0


def self_test():
    print("自检：金额换算、日期识别、项目名去噪、去重、打分")
    bad = 0

    cases = [("380万元", 380.0), ("380万", 380.0), ("1,200,000元", 120.0), ("1200000", 120.0),
             ("3000", 3000.0), (450, 450.0), ("1.2亿", 12000.0), ("50-80万元", 80.0),
             ("约 620 万元（含税）", 620.0)]
    for raw, want in cases:
        got, _ = parse_money(raw)
        if got is None or abs(got - want) > 1e-6:
            print(f"  ✘ 金额「{raw}」→ {got}，应为 {want}")
            bad += 1
    if parse_money("")[0] is not None or parse_money("面议")[0] is not None:
        print("  ✘ 空值和「面议」应该返回 None")
        bad += 1

    today = dt.date(2026, 12, 4)
    dcases = [("2026-12-20", dt.date(2026, 12, 20)), ("2026/12/20", dt.date(2026, 12, 20)),
              ("2026年12月20日", dt.date(2026, 12, 20)), ("2026-12-20 09:30:00", dt.date(2026, 12, 20)),
              ("20261220", dt.date(2026, 12, 20)), (dt.datetime(2026, 12, 20, 9, 30), dt.date(2026, 12, 20))]
    for raw, want in dcases:
        if parse_date(raw) != want:
            print(f"  ✘ 日期「{raw}」→ {parse_date(raw)}，应为 {want}")
            bad += 1
    if parse_date("下周三") is not None:
        print("  ✘ 「下周三」应该认不出来")
        bad += 1

    a = norm_name("成都市智慧交通信号优化系统建设项目")
    b = norm_name("成都智慧交通信号优化系统建设项目（二次招标）")
    if a == b:
        print("  ✘ 只差「市」的两个名字不该算同一个")
        bad += 1
    c = norm_name("成都市 智慧交通信号优化系统建设项目（二次招标）")
    if a != c:
        print(f"  ✘ 加了空格和「二次招标」应该归一：{a} vs {c}")
        bad += 1

    rows = [
        {"title": "甲项目", "buyer": "某局", "region": "四川省成都市", "industry": "软件开发",
         "method": "公开招标", "url": "", "budget": 300.0, "budget_raw": "300万元", "budget_note": "",
         "publish": today, "publish_raw": "", "deadline": today + dt.timedelta(days=20), "deadline_raw": ""},
        {"title": "甲项目", "buyer": "某局", "region": "四川省成都市", "industry": "软件开发",
         "method": "公开招标", "url": "", "budget": 302.0, "budget_raw": "302万元", "budget_note": "",
         "publish": today, "publish_raw": "", "deadline": today + dt.timedelta(days=20), "deadline_raw": ""},
    ]
    ks = []
    if dup_reason(prepare(rows, today)[1], prepare(rows, today)[:1]) is None:
        print("  ✘ 金额差 <1% 的同名公告应该判重复")
        bad += 1
    s, lv, why = score_item(prepare(rows, today)[0], {"regions": [], "industries": [], "min": None,
                                                     "max": None, "days": None, "method": ""})
    if not (0 <= s <= 100) or lv not in "ABC":
        print(f"  ✘ 分数 {s} / 等级 {lv} 越界")
        bad += 1
    if s < 75:
        print(f"  ⚠ 默认画像下的对口项目只得了 {s} 分（{why}）")
    if bad:
        print(f"结论：{bad} 个算例不对，先别用。")
        return 2
    print("  ✔ 金额 10 种、日期 6 种、项目名去噪、重复判定、打分边界都过")
    print("结论：引擎正常，可以 filter。")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读 .xlsx 公告表、能写精选清单")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写筛选说明 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("读表：.xlsx / .csv；表头自动识别（项目名称、采购单位、地区、预算金额、发布时间、截止时间、行业、采购方式、公告链接）")
    print("金额：万元 / 元 / 亿 自动换成万元；日期：2026-12-20、2026/12/20、2026年12月20日、20261220 都认")
    print("这个技能在本机运行：不联网、不用 Key、不上传公告数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


# ---------- 示例数据 ----------

CITIES = [("四川", "成都"), ("四川", "绵阳"), ("四川", "德阳"), ("重庆", "渝北"), ("重庆", "万州"),
          ("陕西", "西安"), ("湖北", "武汉"), ("湖南", "长沙"), ("河南", "郑州"), ("安徽", "合肥"),
          ("江苏", "南京"), ("江苏", "苏州"), ("浙江", "杭州"), ("浙江", "宁波"), ("广东", "广州"),
          ("广东", "深圳"), ("广东", "佛山"), ("北京", "朝阳"), ("天津", "滨海"), ("山东", "青岛"),
          ("山东", "济南"), ("辽宁", "沈阳"), ("辽宁", "大连"), ("云南", "昆明"), ("贵州", "贵阳"),
          ("广西", "南宁"), ("福建", "福州"), ("福建", "厦门"), ("江西", "南昌"), ("河北", "石家庄"),
          ("山西", "太原"), ("甘肃", "兰州"), ("新疆", "乌鲁木齐"), ("海南", "海口"), ("吉林", "长春"),
          ("黑龙江", "哈尔滨")]

ORGS = ["市教育局", "市第一人民医院", "市交通运输局", "市公安局", "市大数据中心", "市城市管理局",
        "职业技术学院", "市生态环境局", "市水务集团", "市投资集团", "市文旅局", "市人社局",
        "市住建局", "市中心医院", "市应急管理局", "市农业农村局"]

# (行业, 项目名模板, 预算下限, 预算上限)
INDUSTRIES = [
    ("软件开发", ["业务管理系统软件开发项目", "移动端应用开发项目", "数据治理平台软件开发项目"], 80, 600),
    ("系统集成", ["机房系统集成及运维项目", "指挥中心系统集成项目", "视频会议系统建设项目"], 200, 1500),
    ("信息化建设", ["信息化平台建设项目", "办公自动化系统升级项目", "数字档案管理系统建设项目"], 100, 900),
    ("智慧城市", ["智慧园区建设项目", "智慧停车管理平台项目", "城市运行管理服务平台项目"], 500, 5000),
    ("数据中心", ["数据中心机房改造项目", "云资源池扩容项目"], 300, 2000),
    ("网络安全", ["网络安全等级保护测评项目", "边界安全防护设备采购项目"], 50, 300),
    ("安防监控", ["公共区域视频监控升级项目", "智能安防系统建设项目"], 80, 800),
    ("医疗设备", ["彩超及监护设备采购项目", "检验科设备采购项目"], 100, 1200),
    ("办公家具", ["办公家具采购项目", "会议室桌椅采购项目"], 20, 150),
    ("物业管理", ["办公楼物业管理服务项目", "园区保洁及绿化服务项目"], 100, 600),
    ("装修工程", ["办公楼装修改造项目", "实验室装修工程项目"], 50, 800),
    ("道路施工", ["市政道路提升改造项目", "雨污管网改造工程项目"], 1000, 8000),
    ("绿化养护", ["道路绿化养护服务项目"], 100, 600),
    ("图书采购", ["中小学图书采购项目"], 30, 200),
    ("印刷服务", ["宣传资料印刷服务项目"], 10, 80),
    ("车辆采购", ["公务用车采购项目"], 100, 600),
    ("检测服务", ["水质检测服务项目"], 20, 200),
    ("培训服务", ["教师能力提升培训服务项目"], 10, 100),
    ("咨询服务", ["项目可行性研究咨询服务项目"], 20, 150),
]

METHODS = [("公开招标", 55), ("竞争性磋商", 20), ("邀请招标", 8), ("竞争性谈判", 7), ("询价", 6), ("单一来源", 4)]


def region_of(prov, city):
    if prov in ("北京", "天津", "重庆"):
        return f"{prov}市{city}区"
    return f"{prov}省{city}市"


def budget_cell(v, rng):
    r = rng.random()
    if r < 0.55:
        return f"{v:.0f}万元"
    if r < 0.75:
        return int(round(v * 10000))
    if r < 0.9:
        return f"{int(round(v * 10000)):,}元"
    return float(v) if v < 10000 else f"{v:.0f}万元"


def sample_rows(today, n=46):
    rng = random.Random(20260101)
    out = []
    for i in range(n):
        prov, city = CITIES[i % len(CITIES)]
        ind, tpls, lo, hi = INDUSTRIES[i % len(INDUSTRIES)]
        buyer = f"{city}{rng.choice(ORGS)}"
        title = buyer + rng.choice(tpls)
        budget = max(5, int(round(rng.uniform(lo, hi) / 10.0)) * 10)
        method = rng.choices([m for m, _ in METHODS], [w for _, w in METHODS])[0]
        pub = today - dt.timedelta(days=rng.randint(1, 35))
        dl = pub + dt.timedelta(days=rng.randint(6, 42))
        out.append({
            "title": title, "buyer": buyer, "region": region_of(prov, city),
            "industry": ind, "method": method,
            "pub": pub, "dl": dl,
            "budget_cell": budget_cell(budget, rng),
            "url": f"ggzy.example.com/notice/{20260000 + i * 17}.html",
        })
    return out


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = a.today or dt.date.today()
    rows = sample_rows(today)
    n_base = len(rows)

    # ① 完全重复行：整个第 3 条再抄一遍
    rows.append(dict(rows[2]))
    dup_exact = len(rows) - 1
    # ② 同项目改名重复：同一条加了「（二次招标）」，金额差 0.2%
    r7 = rows[7]
    v7 = parse_money(r7["budget_cell"])[0] or 100.0
    renamed = dict(r7)
    renamed["title"] = r7["title"] + "（二次招标）"
    renamed["budget_cell"] = f"{v7 * 1.002:.1f}万元"
    rows.append(renamed)
    dup_rename = len(rows) - 1
    # ③ 预算金额空
    rows[11]["budget_cell"] = ""
    blank_budget = 11
    # ④ 截止日期早于发布日期
    rows[15]["pub"] = today - dt.timedelta(days=10)
    rows[15]["dl"] = today - dt.timedelta(days=25)
    bad_date = 15

    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "标讯示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "标讯数据"
    ws["A1"] = f"示例：{len(rows)} 条招标公告（编的，只用来试 check / filter）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["项目名称", "采购单位", "地区", "预算金额", "发布时间", "截止时间", "行业", "采购方式", "公告链接"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, r in enumerate(rows, 3):
        dl = r["dl"] if i % 3 == 0 else f"{r['dl'].year}年{r['dl'].month}月{r['dl'].day}日"
        vals = [r["title"], r["buyer"], r["region"], r["budget_cell"] if r["budget_cell"] != "" else None,
                r["pub"], dl, r["industry"], r["method"], r["url"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 5:
                c.number_format = "yyyy-mm-dd"
            if j == 6 and isinstance(v, dt.date):
                c.number_format = "yyyy-mm-dd"
            if j == 4 and isinstance(v, (int, float)):
                c.number_format = "#,##0"
    for j, w in enumerate([46, 22, 16, 15, 12, 14, 12, 12, 42], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"

    ws2 = wb.create_sheet("说明")
    for i, t in enumerate([
        f"共 {len(rows)} 条公告，日期按 {today.isoformat()} 往前推，数字和单位都是编的。",
        "表头就是采购平台导出的常见写法：项目名称、采购单位、地区、预算金额、发布时间、截止时间、行业、采购方式、公告链接。",
        "预算金额故意混了几种写法：380万元 / 3800000（元）/ 1,200,000元 / 纯数字（万元）。",
        "截止时间故意混了 2026-12-20 和 2026年12月20日 两种写法。",
        "",
        "故意留了 4 处问题：",
        "① 有一行和前面某行完全重复（连链接都一样）。",
        "② 同一个项目改了名（加了「二次招标」），预算差 0.2%，会被判「同项目改名重复」。",
        "③ 有一行预算金额是空的，filter 会标「金额待确认」，不参与金额区间但保留在清单里。",
        "④ 有一行截止日期早于发布日期，check 会报 ✘。",
        "",
        "接着跑：check 标讯示例.xlsx　和　filter 标讯示例.xlsx --region 四川,重庆 --min 100 --max 5000",
    ], 1):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 96
    wb.save(str(out))

    def xrow(i):
        return i + 3

    print(f"已存：{out}")
    print(f"{len(rows)} 条公告（{len(CITIES)} 个城市、{len(INDUSTRIES)} 个行业），故意留了 4 处问题：")
    print(f"  · 第 {xrow(dup_exact)} 行：和第 {xrow(2)} 行完全重复（连链接都一样）")
    print(f"  · 第 {xrow(dup_rename)} 行：第 {xrow(7)} 行改了名（加「二次招标」），预算只差 0.2%")
    print(f"  · 第 {xrow(blank_budget)} 行：预算金额是空的")
    print(f"  · 第 {xrow(bad_date)} 行：截止日期早于发布日期")
    print(f"\n接着跑：check {out.name}　和　filter {out.name} --region 四川,重庆 --min 100 --max 5000")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="bf.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def add_common(c):
        c.add_argument("file", nargs="?", help="公告表（.xlsx 或 .csv，表头自动识别）")
        c.add_argument("--region", help="地区，逗号分隔，如 四川,重庆")
        c.add_argument("--min", dest="min_", type=float, help="最低预算（万元）")
        c.add_argument("--max", dest="max_", type=float, help="最高预算（万元）")
        c.add_argument("--industry", help="行业关键词，逗号分隔，第一个当主词，如 软件开发,系统集成")
        c.add_argument("--deadline-days", type=int, help="至少还剩几天（按今天算）")
        c.add_argument("--method", help="采购方式，如 公开招标")
        c.add_argument("--keep-expired", action="store_true", help="保留已过截止的公告（默认筛掉）")
        c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")
        c.add_argument("--today", type=dt.date.fromisoformat, help=argparse.SUPPRESS)

    c = s.add_parser("filter", help="去重、按条件筛、打分排序，出精选清单 Excel 和筛选说明 Word")
    add_common(c)
    c = s.add_parser("check", help="检查表头和每条公告（✘ / ⚠ / ·）；不带文件则自检引擎")
    add_common(c)
    c = s.add_parser("sample", help="造一份 48 条的招标公告示例表")
    c.add_argument("--out")
    c.add_argument("--today", type=dt.date.fromisoformat, help=argparse.SUPPRESS)
    return hk.run(p, {"filter": cmd_filter, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
