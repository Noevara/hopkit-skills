"""NPS 净推荐值统计：读问卷结果（编号、0–10 评分、分组、日期、开放题），算推荐者 / 被动 / 贬损者
占比和 NPS，按分组和月份对比，样本量不足提示，95% 误差区间，开放题按内置关键词粗分类；
出统计 Excel 和贬损者跟进清单。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import math
import random
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("NPS 只按问卷里的 0–10 评分算：样本不是随机抽样的话（比如只问了愿意填的人），结果只能当参考；"
            "分组样本少于 30 份的波动很大，误差区间宽过 20 个点就别拿来考核。")

SMALL_N = 30      # 样本少于这个数，标「样本少」
Z95 = 1.96        # 95% 置信
OPEN_MAX = 500    # 开放题超过这个长度截断着显示

SCORE_ALIASES = {
    "no": ("编号", "问卷编号", "答卷编号", "序号", "id", "答卷id", "记录号", "单号"),
    "score": ("评分", "得分", "分数", "nps", "nps评分", "推荐度", "推荐分", "推荐意愿", "打分",
              "净推荐值", "评分0-10", "score"),
    "date": ("日期", "填写日期", "提交日期", "回收日期", "答卷日期", "时间", "提交时间", "填写时间", "date"),
    "open": ("开放题", "开放题回答", "建议", "意见", "反馈", "留言", "其他建议", "意见建议", "补充说明",
             "开放题内容", "评语", "备注", "原因"),
    "who": ("客户", "客户名称", "受访人", "姓名", "联系人", "会员号", "手机号"),
}
# 分组维度：表头里出现哪个就按哪个维度分组，可以同时有好几个
DIMS = {
    "门店": ("门店", "门店名称", "店面", "店名", "网点", "分公司", "城市"),
    "产品": ("产品", "产品名称", "产品线", "型号", "品类", "服务项目"),
    "渠道": ("渠道", "来源渠道", "购买渠道", "获客渠道", "来源", "平台", "销售渠道"),
    "区域": ("区域", "大区", "地区", "省份", "片区"),
    "部门": ("部门", "事业部", "团队", "业务线"),
    "分组": ("分组", "分组名称", "组别", "类别", "客户类型", "会员等级", "等级", "群体"),
}
DIM_ORDER = ["门店", "产品", "渠道", "区域", "部门", "分组"]
DIM_ALIASES = {k: tuple(v) for k, v in DIMS.items()}

# 开放题关键词：按顺序匹配，命中第一个就算这一类；同一句命中多类时其余记到「同类提及」
CATS = [
    ("价格", ("贵", "价格", "性价比", "优惠", "折扣", "便宜", "收费", "加价", "不值", "贵了")),
    ("售后", ("售后", "退换", "退款", "维修", "保修", "投诉", "没人管", "处理慢", "推诿", "返修")),
    ("产品质量", ("质量", "品质", "坏了", "故障", "破损", "次品", "不好用", "掉漆", "瑕疵", "不结实")),
    ("服务态度", ("态度", "服务", "耐心", "热情", "冷漠", "不理", "态度差", "服务差", "不专业", "敷衍")),
    ("物流配送", ("物流", "快递", "配送", "发货", "到货", "送货", "运费", "包装", "物流慢")),
    ("功能体验", ("功能", "操作", "界面", "卡顿", "难用", "体验", "流程", "复杂", "不方便", "系统")),
    ("门店环境", ("环境", "停车", "排队", "等位", "卫生", "座位", "店太小", "位置")),
    ("专业能力", ("专业", "讲解", "介绍", "顾问", "解答", "说不清", "不懂", "培训", "解释")),
    ("等待时间", ("慢", "等了", "时间长", "拖延", "效率", "太久", "速度")),
]
CAT_ACTION = {
    "价格": "回访说明价格构成和优惠政策，看看对标竞品差在哪，必要时给一张定向券",
    "售后": "售后负责人当天回电，确认问题和处理时限，处理完再回访一次",
    "产品质量": "记下批号和型号，转质量部门排查，先给换货或补偿",
    "服务态度": "门店/团队负责人回访致歉，调出当次服务记录复盘，纳入培训",
    "物流配送": "核对发货和签收时间，说明时效，异常订单给补发或运费补偿",
    "功能体验": "产品经理访谈一次，记下具体卡点，排进下个迭代",
    "门店环境": "现场检查环境和服务动线，能改的当周改，改不了的说明",
    "专业能力": "安排资深顾问二次回访，补齐讲解，抽查同类客户的沟通记录",
    "等待时间": "看看是人员不够还是流程卡住，给出预计等待时间并主动告知",
    "其他": "先电话回访问清楚具体不满，再分类转给对应负责人",
}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


# ---------- 读表 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s _]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "").replace("？", "").replace("?", "")


def detect_columns(headers, aliases, order):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in order:
        for i, h in enumerate(hs):
            if i not in used and h and h in aliases[role]:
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
            hit = [a for a in aliases[role] if len(a) > 1 and a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def detect_dims(headers):
    hs = [norm(h) for h in headers]
    found = {}
    for dim in DIM_ORDER:
        for i, h in enumerate(hs):
            if i in found.values() or not h:
                continue
            if h in DIM_ALIASES[dim] or any(a in h for a in DIM_ALIASES[dim] if len(a) > 1):
                found[dim] = i
                break
    return found


def find_header(rows):
    best = (-1, None, {}, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, SCORE_ALIASES, ["no", "score", "date", "open", "who"])
        if "score" not in cols:
            continue
        sc = len(cols) + (4 if "score" in cols else 0)
        if sc > best[0]:
            best = (sc, i, cols, detect_dims(r))
    return best[1], best[2], best[3]


def open_book(f):
    suffix = f.suffix.lower()
    if suffix == ".csv":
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
        out = []
        for name in wb.sheetnames:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                out.append((name, rows[:200000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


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
            try:
                return date(x // 10000, x // 100 % 100, x % 100)
            except ValueError:
                return None
        if 20000 <= x <= 80000:
            return EXCEL_EPOCH + timedelta(days=x)
        return None
    m = DATE_RE.search(str(v).strip())
    if not m:
        return None
    try:
        if m.group("y4"):
            return date(int(m.group("y4")), int(m.group("m4")), int(m.group("d4")))
        return date(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")))
    except ValueError:
        return None


def cell_str(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def to_score(v):
    """0–10 的整数评分；认 8、8.0、'8'、'8 分'、'８'；认不出返回 None"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        x = float(v)
    else:
        s = str(v).strip().translate(str.maketrans("０１２３４５６７８９", "0123456789"))
        s = s.replace("分", "").replace(" ", "")
        if not re.fullmatch(r"\d+(?:\.0+)?", s):
            return None
        x = float(s)
    if x != int(x) or not 0 <= x <= 10:
        return None
    return int(x)


# ---------- 核心计算（check 自检也走这里） ----------

def nps(scores):
    """推荐者 9–10、被动 7–8、贬损者 0–6；NPS = 推荐者占比 − 贬损者占比（百分点）。
    95% 区间：Var = (p_pro + p_det − (p_pro − p_det)²) / n，±1.96·√Var。"""
    n = len(scores)
    if n == 0:
        return {"n": 0, "pro": 0, "pas": 0, "det": 0, "ppro": None, "ppas": None, "pdet": None,
                "nps": None, "se": None, "lo": None, "hi": None, "half": None, "small": True}
    pro = sum(1 for s in scores if s >= 9)
    det = sum(1 for s in scores if s <= 6)
    pas = n - pro - det
    ppro, pdet = pro / n, det / n
    val = (ppro - pdet) * 100
    var = (ppro + pdet - (ppro - pdet) ** 2) / n
    half = Z95 * math.sqrt(var) * 100
    lo, hi = max(-100.0, val - half), min(100.0, val + half)
    return {"n": n, "pro": pro, "pas": pas, "det": det, "ppro": ppro, "ppas": pas / n, "pdet": pdet,
            "nps": val, "se": math.sqrt(var) * 100, "lo": lo, "hi": hi, "half": half, "small": n < SMALL_N}


def classify(text):
    t = (text or "").strip()
    if not t:
        return "未填"
    for name, kws in CATS:
        if any(k in t for k in kws):
            return name
    return "其他"


def mean_score(scores):
    return sum(scores) / len(scores) if scores else None


def fp(x, nd=1):
    return "—" if x is None else f"{x:.{nd}f}"


# ---------- 读入 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f)
    best = None
    for name, rows in sheets:
        hrow, cols, dims = find_header(rows)
        if hrow is None:
            continue
        if best is None or len(cols) + len(dims) > best[0]:
            best = (len(cols) + len(dims), name, rows, hrow, cols, dims)
    if best is None:
        raise hk.UserError("没认出问卷表：至少要有一列 0–10 的评分（表头写 评分 / 得分 / NPS / 推荐度）")
    _, sheet, rows, hrow, cols, dims = best
    if getattr(a, "group", None):
        want = [g.strip() for g in re.split(r"[,，、\s]+", a.group) if g.strip()]
        hs = [norm(h) for h in rows[hrow]]
        dims = {}
        for w in want:
            i = next((i for i, h in enumerate(hs) if h and (w.lower() in h or norm(w) == h)), None)
            if i is None:
                raise hk.UserError(f"--group 里的「{w}」在表头里找不到；表头有：{'、'.join(cell_str(x) for x in rows[hrow] if cell_str(x))}")
            dims[w] = i
        if not dims:
            raise hk.UserError("--group 没写对，写成 --group 门店 或 --group 门店,渠道")
    if not dims:
        dims = {}

    recs, prob = [], []
    seen = {}
    for i in range(hrow + 1, len(rows)):
        r = rows[i] or []

        def g(role):
            return r[cols[role]] if role in cols and cols[role] < len(r) else None

        no = cell_str(g("no"))
        raw = g("score")
        text = cell_str(g("open"))
        vals = [cell_str(r[j]) for j in dims.values() if j < len(r)]
        if not no and raw in (None, "") and not text and not any(vals):
            continue
        if no == "":
            no = f"第{i + 1}行"
        score = to_score(raw)
        d = parse_date(g("date"))
        if score is None:
            prob.append(("✘", f"第 {i + 1} 行（{no}）",
                         f"评分「{cell_str(raw)}」不是 0–10 的整数，跳过",
                         "只填 0 到 10 的整数；10 分制之外的量表先换算成 0–10（比如 5 星 ×2）"))
            continue
        if "date" in cols and d is None and cell_str(g("date")):
            prob.append(("⚠", f"第 {i + 1} 行（{no}）", f"日期「{cell_str(g('date'))}」认不出，按「未填」算",
                         "写成 2026-11-05 这样，带年份"))
        if no in seen:
            prob.append(("✘", f"第 {i + 1} 行（{no}）", f"编号和{seen[no]}重复，按第一次出现的算",
                         "一个编号一行；重复提交要先去重再统计"))
            continue
        seen[no] = f"第 {i + 1} 行"
        grp = {}
        for dim, j in dims.items():
            v = cell_str(r[j]) if j < len(r) else ""
            grp[dim] = v or "未填"
        recs.append({"no": no, "score": score, "date": d, "text": text,
                     "who": cell_str(g("who")), "grp": grp})
    if not recs:
        raise hk.UserError("表头认出来了，但一份有效答卷也没读到：检查评分列是不是空着或者写的不是数字")

    groups = {}
    for dim in dims:
        for v in dict.fromkeys(r["grp"][dim] for r in recs):
            groups.setdefault(dim, []).append(v)
    return f, sheet, dims, recs, prob, groups


# ---------- 分组统计 ----------

def group_stats(recs):
    out = {}
    for r in recs:
        for dim, v in r["grp"].items():
            out.setdefault(dim, {}).setdefault(v, []).append(r["score"])
    return out


def month_stats(recs):
    out = {}
    for r in recs:
        if r["date"] is None:
            continue
        key = date(r["date"].year, r["date"].month, 1)
        out.setdefault(key, []).append(r["score"])
    return dict(sorted(out.items()))


# ---------- Excel ----------

def nps_fill(v):
    """NPS 上色：正绿负红，0 附近白"""
    if v is None:
        return None
    if v > 0:
        g = int(255 - min(v / 70, 1) * 140)
        return "FF%02X%02X" % (g, g)
    if v < 0:
        r = int(255 - min(-v / 70, 1) * 80)
        return "%02XD9D9" % r
    return "FFFFFF"


def write_xlsx(out, recs, dims, prob, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    hf = PatternFill("solid", fgColor="DCE6F1")
    bold = Font(bold=True)
    red = PatternFill("solid", fgColor="FFD9D9")
    green = PatternFill("solid", fgColor="E2EFDA")
    grey = PatternFill("solid", fgColor="EDEDED")

    def header(ws, r, heads, widths=None):
        for j, h in enumerate(heads, 1):
            c = ws.cell(r, j, h)
            c.font = bold
            c.fill = hf
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        for j, w in enumerate(widths or [], 1):
            ws.column_dimensions[get_column_letter(j)].width = w

    def put_nps(ws, r, c0, st):
        c = ws.cell(r, c0, st["nps"])
        c.number_format = "0.0"
        c.fill = PatternFill("solid", fgColor=nps_fill(st["nps"]))

    scores = [r["score"] for r in recs]
    allst = nps(scores)
    dates = sorted(r["date"] for r in recs if r["date"])
    span = f"{dates[0]} 到 {dates[-1]}" if dates else "日期未填"

    wb = Workbook()
    ws = wb.active
    ws.title = "汇总"
    ws["A1"] = f"NPS 净推荐值统计（{span}，共 {len(recs)} 份）"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = f"数据来源：{meta['file']} · {meta['sheet']}"
    ws["A3"] = ("口径：9–10 推荐者，7–8 被动，0–6 贬损者；NPS = 推荐者占比 − 贬损者占比（百分点点数）；"
                "95% 区间按 NPS 方差 (p推荐 + p贬损 − (p推荐 − p贬损)²)/n 算，±1.96·√方差，超出 −100~100 按边界截断。")
    header(ws, 5, ["指标", "份数", "占比", "平均分"], [16, 10, 10, 10])
    rows = [("推荐者（9–10 分）", allst["pro"], allst["ppro"],
             mean_score([s for s in scores if s >= 9])),
            ("被动者（7–8 分）", allst["pas"], allst["ppas"], mean_score([s for s in scores if 7 <= s <= 8])),
            ("贬损者（0–6 分）", allst["det"], allst["pdet"], mean_score([s for s in scores if s <= 6]))]
    for i, (name, n, share, avg) in enumerate(rows, 6):
        ws.cell(i, 1, name)
        ws.cell(i, 2, n)
        c = ws.cell(i, 3, share)
        c.number_format = "0.0%"
        ws.cell(i, 4, None if avg is None else round(avg, 2))
        ws.cell(i, 1).fill = green if name.startswith("推荐") else (red if name.startswith("贬损") else grey)
    ws.cell(9, 1, "全体平均分").font = bold
    ws.cell(9, 4, round(mean_score(scores), 2))
    ws.cell(10, 1, "NPS").font = bold
    put_nps(ws, 10, 2, allst)
    ws.cell(10, 3, "95% 区间")
    ws.cell(10, 4, f"{fp(allst['lo'])} ~ {fp(allst['hi'])}")
    ws.cell(11, 1, "样本判断").font = bold
    ws.cell(11, 2, "样本少（n<30），波动大" if allst["small"] else f"样本量够（n≥{SMALL_N}）")
    ws.cell(11, 2).fill = red if allst["small"] else green
    ws.cell(12, 1, "误差").font = bold
    ws.cell(12, 2, f"±{fp(allst['half'])} 个点（95% 置信）")
    ws["A14"] = DISCLAIM

    # 按分组
    gs = group_stats(recs)
    if gs:
        w = wb.create_sheet("按分组")
        w["A1"] = ("每个分组单独算 NPS；份数 <30 标「样本少」，误差区间会宽过 20 个点；"
                   "「与整体差」= 本组 NPS − 全体 NPS")
        heads = ["分组维度", "分组", "份数", "推荐者", "被动", "贬损者", "推荐者占比", "贬损者占比",
                 "NPS", "95% 下限", "95% 上限", "平均分", "与整体差", "判断"]
        header(w, 2, heads, [10, 16, 8, 8, 8, 8, 11, 11, 8, 9, 9, 8, 10, 16])
        r = 3
        for dim in [d for d in DIM_ORDER if d in gs] + [d for d in gs if d not in DIM_ORDER]:
            items = []
            for v, sc in gs[dim].items():
                items.append((v, sc, nps(sc)))
            items.sort(key=lambda x: (x[2]["nps"] is None, -(x[2]["nps"] or 0.0), -x[2]["n"]))
            for v, sc, st in items:
                vals = [dim, v, st["n"], st["pro"], st["pas"], st["det"], st["ppro"], st["pdet"], st["nps"],
                        st["lo"], st["hi"], round(mean_score(sc), 2), (st["nps"] or 0) - (allst["nps"] or 0),
                        "样本少" if st["small"] else ""]
                for j, x in enumerate(vals, 1):
                    c = w.cell(r, j, x)
                    if j in (7, 8):
                        c.number_format = "0.0%"
                    elif j in (9, 10, 11, 13):
                        c.number_format = "0.0"
                put_nps(w, r, 9, st)
                if st["small"]:
                    w.cell(r, 14).fill = red
                r += 1
            r += 1
        w.freeze_panes = "C3"

    # 按月
    ms = month_stats(recs)
    if ms:
        w = wb.create_sheet("按月")
        w["A1"] = "按月看 NPS 走势；月份没填的答卷不进这张表（在「汇总」里还是算进去的）"
        header(w, 2, ["月份", "份数", "推荐者", "被动", "贬损者", "NPS", "95% 下限", "95% 上限", "较上月", "判断"],
               [12, 8, 8, 8, 8, 8, 9, 9, 9, 16])
        prev = None
        r = 3
        for m, sc in ms.items():
            st = nps(sc)
            vals = [f"{m.year}-{m.month:02d}", st["n"], st["pro"], st["pas"], st["det"], st["nps"],
                    st["lo"], st["hi"], None if prev is None else st["nps"] - prev, "样本少" if st["small"] else ""]
            for j, x in enumerate(vals, 1):
                c = w.cell(r, j, x)
                if j in (6, 7, 8, 9):
                    c.number_format = "+0.0;-0.0;0.0"
            put_nps(w, r, 6, st)
            if st["small"]:
                w.cell(r, 10).fill = red
            prev = st["nps"]
            r += 1

    # 开放题分类
    texts = [r for r in recs if r["text"]]
    if texts:
        w = wb.create_sheet("开放题分类")
        w["A1"] = ("开放题按内置关键词粗分类（价格、售后、产品质量、服务态度、物流配送、功能体验、门店环境、"
                   "专业能力、等待时间、其他）：一句话命中多类时只算最先命中的那一类，关键词只是筛子，原文要自己看")
        header(w, 2, ["分类", "提及数", "占填写数", "其中推荐者", "其中贬损者", "平均分", "常见说法"], [14, 9, 10, 11, 11, 9, 40])
        buckets = {}
        for r in texts:
            buckets.setdefault(classify(r["text"]), []).append(r)
        samples = {}
        for cat, rs in buckets.items():
            samples.setdefault(cat, sorted(rs, key=lambda x: len(x["text"]), reverse=True)[:1])
        r = 3
        order = [c for c, _ in CATS] + ["未填", "其他"]
        for cat in [c for c in order if c in buckets] + [c for c in buckets if c not in order]:
            rs = buckets[cat]
            sc = [x["score"] for x in rs]
            vals = [cat, len(rs), len(rs) / len(texts), sum(1 for s in sc if s >= 9), sum(1 for s in sc if s <= 6),
                    round(mean_score(sc), 2), (samples[cat][0]["text"] if samples.get(cat) else "")[:40]]
            for j, x in enumerate(vals, 1):
                c = w.cell(r, j, x)
                if j == 3:
                    c.number_format = "0.0%"
            r += 1
        w.column_dimensions["G"].width = 46

    # 贬损者跟进清单
    dets = [r for r in recs if r["score"] <= 6]
    if dets:
        w = wb.create_sheet("贬损者清单")
        w["A1"] = (f"{len(dets)} 位贬损者（0–6 分），按分数从低到高排；后面三列留空给你填跟进人、"
                   "跟进结果和下次回访日期，填完存着，下个月再跑一次对比")
        heads = ["编号", "评分"]
        heads += [d for d in DIM_ORDER if d in dims] + [d for d in dims if d not in DIM_ORDER]
        heads += ["日期", "问题分类", "开放题原文", "建议动作", "跟进人", "跟进结果", "回访日期"]
        header(w, 2, heads, [12, 7] + [12] * len(dims) + [11, 11, 46, 40, 9, 16, 11])
        for i, r in enumerate(sorted(dets, key=lambda x: (x["score"], x["date"] or date(2100, 1, 1))), 3):
            vals = [r["no"], r["score"]] + [r["grp"][d] for d in dims] + [
                r["date"] or "—", classify(r["text"]), r["text"][:OPEN_MAX],
                CAT_ACTION.get(classify(r["text"]), CAT_ACTION["其他"])]
            for j, x in enumerate(vals, 1):
                c = w.cell(i, j, x)
                if isinstance(x, date):
                    c.number_format = "yyyy-mm-dd"
                if r["score"] <= 3:
                    c.fill = red
        w.freeze_panes = "C3"

    wb.save(str(out))
    return allst, gs, ms, dets


# ---------- 命令 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n):
    s = str(s)
    return s + " " * max(n - dw(s), 0)


def cmd_score(a):
    f, sheet, dims, recs, prob, groups = load(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(out_dir / "NPS统计.xlsx")
    meta = {"file": f.name, "sheet": sheet}
    allst, gs, ms, dets = write_xlsx(out, recs, dims, prob, meta)

    dates = sorted(r["date"] for r in recs if r["date"])
    print(f"读表：{f.name}（工作表「{sheet}」）　{len(recs)} 份有效答卷"
          + (f"　{dates[0]} 到 {dates[-1]}" if dates else ""))
    print("分组维度：" + ("、".join(groups) if groups else "没认出来（表头写 门店 / 产品 / 渠道 / 区域 / 部门 / 分组）"))

    print("\n一、总体")
    print(f"  推荐者 {allst['pro']}（{fp(allst['ppro'] * 100)}%）　被动 {allst['pas']}（{fp(allst['ppas'] * 100)}%）　"
          f"贬损者 {allst['det']}（{fp(allst['pdet'] * 100)}%）")
    print(f"  NPS = {fp(allst['nps'])}　95% 区间 {fp(allst['lo'])} ~ {fp(allst['hi'])}（±{fp(allst['half'])}）"
          + ("　⚠ 样本少，波动大" if allst["small"] else ""))
    print(f"  平均分 {fp(mean_score([r['score'] for r in recs]), 2)}")

    for dim in [d for d in DIM_ORDER if d in gs] + [d for d in gs if d not in DIM_ORDER]:
        print(f"\n二、按{dim}")
        items = sorted(((v, nps(sc)) for v, sc in gs[dim].items()),
                       key=lambda x: (x[1]["nps"] is None, -(x[1]["nps"] or 0.0)))
        for v, st in items:
            flag = "　样本少" if st["small"] else ""
            print(f"  {pad(v, 16)} {st['n']:>4} 份　NPS {fp(st['nps']):>6}　"
                  f"95% {fp(st['lo']):>7} ~ {fp(st['hi']):>6}{flag}")
        best, worst = items[0], items[-1]
        if len(items) > 1:
            print(f"  最好：{best[0]}（{fp(best[1]['nps'])}）；最差：{worst[0]}（{fp(worst[1]['nps'])}），"
                  f"差 {fp((best[1]['nps'] or 0) - (worst[1]['nps'] or 0))} 个点")

    if ms:
        print("\n三、按月")
        for m, sc in ms.items():
            st = nps(sc)
            print(f"  {m.year}-{m.month:02d}　{st['n']:>4} 份　NPS {fp(st['nps']):>6}"
                  f"　推荐 {st['pro']}／贬损 {st['det']}" + ("　样本少" if st["small"] else ""))

    texts = [r for r in recs if r["text"]]
    if texts:
        buckets = {}
        for r in texts:
            buckets.setdefault(classify(r["text"]), []).append(r)
        print(f"\n四、开放题：{len(texts)} 份填了，按关键词粗分（只是筛子，原文要自己看）")
        for cat, rs in sorted(buckets.items(), key=lambda x: -len(x[1]))[:6]:
            print(f"  {pad(cat, 10)} {len(rs):>3} 条　贬损 {sum(1 for x in rs if x['score'] <= 6)} 条")

    print(f"\n五、贬损者：{len(dets)} 人，清单在「贬损者清单」表，带建议动作")
    bad = sum(1 for p in prob if p[0] == "✘")
    print(f"\n数据检查：✘ {bad} 条，⚠ {sum(1 for p in prob if p[0] == '⚠')} 条"
          + ("（跑 check 文件名 看明细）" if prob else ""))
    print(f"\n已生成：{out}")
    print("  表：汇总、按分组（如有）、按月（如日期可认）、开放题分类（如有开放题）、贬损者清单")
    print("\n" + DISCLAIM)
    return 0


def selftest():
    cases = []

    def eq(name, got, want):
        ok = got == want if not isinstance(want, float) else abs(got - want) < 1e-6
        cases.append(ok)
        print(f"  {'✔' if ok else '✘'} {name}：得到 {got}，应为 {want}")

    print("算例 1：10 份评分 [10,9,9,8,7,6,5,3,10,0]")
    st = nps([10, 9, 9, 8, 7, 6, 5, 3, 10, 0])
    eq("推荐者（9–10）", st["pro"], 4)
    eq("被动者（7–8）", st["pas"], 2)
    eq("贬损者（0–6）", st["det"], 4)
    eq("推荐者占比 40%", round(st["ppro"], 4), 0.4)
    eq("贬损者占比 40%", round(st["pdet"], 4), 0.4)
    eq("NPS = 40% − 40% = 0", st["nps"], 0.0)
    eq("NPS 标准差 = 100×√0.08 = 28.28 个点", round(st["se"], 2), 28.28)
    eq("方差 (0.4+0.4−0²)/10 = 0.08", round((st["se"] / 100) ** 2, 6), 0.08)
    eq("95% 半宽 = 1.96×√0.08 = 55.4 个点", round(st["half"], 1), 55.4)
    eq("95% 区间", (round(st["lo"], 1), round(st["hi"], 1)), (-55.4, 55.4))
    eq("n<30 标样本少", st["small"], True)

    print("算例 2：全是推荐者")
    st2 = nps([10] * 5)
    eq("NPS = 100", st2["nps"], 100.0)
    eq("方差为 0，区间不收窄成宽区间", round(st2["half"], 6), 0.0)
    eq("被动 0", st2["pas"], 0)

    print("算例 3：全是贬损者")
    eq("NPS = −100", nps([0, 3, 5])["nps"], -100.0)

    print("算例 4：边界分数 6 / 7 / 8 / 9 / 10 / 0")
    eq("6 分算贬损", nps([6])["det"], 1)
    eq("7 分算被动", nps([7])["pas"], 1)
    eq("8 分算被动", nps([8])["pas"], 1)
    eq("9 分算推荐", nps([9])["pro"], 1)
    eq("0 分算贬损", nps([0])["det"], 1)

    print("算例 5：区间截断（20 份全推荐也无方差，换 2 份 1 推荐 1 贬损看宽度）")
    st5 = nps([10, 0])
    eq("NPS = 0", st5["nps"], 0.0)
    eq("方差 (0.5+0.5−0²)/2 = 0.5", round((st5["se"] / 100) ** 2, 6), 0.5)
    eq("半宽 = 1.96×0.7071 = 138.6，截断到 ±100", (st5["lo"], st5["hi"]), (-100.0, 100.0))

    print("算例 6：样本量门槛")
    eq("29 份标样本少", nps([9] * 29)["small"], True)
    eq("30 份不标", nps([9] * 30)["small"], False)

    print("算例 7：评分写法")
    eq("'8 分' → 8", to_score("8 分"), 8)
    eq("'8.0' → 8", to_score("8.0"), 8)
    eq("'１０'（全角） → 10", to_score("１０"), 10)
    eq("11 分不认", to_score(11), None)
    eq("8.5 分不认（要整数）", to_score(8.5), None)

    print("算例 8：开放题分类")
    eq("「太贵了，不值这个价」→ 价格", classify("太贵了，不值这个价"), "价格")
    eq("「等了半小时还没人理」→ 等待时间", classify("等了半小时还没人理"), "等待时间")
    eq("「快递太慢」→ 物流配送", classify("快递太慢"), "物流配送")
    eq("空 → 未填", classify("  "), "未填")
    eq("无关词 → 其他", classify("整体还行"), "其他")

    ok = all(cases)
    print(f"\n{sum(cases)}/{len(cases)} 项通过。" + ("结论：计算引擎正常。" if ok else "结论：有算错的，别用，先查脚本。"))
    return 0 if ok else 2


def cmd_check(a):
    if not a.file:
        print("不带文件：用内置小例子自检 NPS 算法\n")
        return selftest()
    f, sheet, dims, recs, prob, groups = load(a)
    dates = sorted(r["date"] for r in recs if r["date"])
    print(f"NPS 数据检查：{f.name}（工作表「{sheet}」）　{len(recs)} 份有效答卷"
          + (f"　{dates[0]} 到 {dates[-1]}" if dates else "　日期都没认出来"))
    print("分组维度：" + ("、".join(f"{d}（{len(groups[d])} 个取值）" for d in groups) if groups else "没认出来"))
    if not dates:
        print("  ⚠ 日期都没认出来：按月走势算不了，日期列写成 2026-11-05 这样")
    print()
    for tag, head in (("✘", "必须改：会漏算或算歪"), ("⚠", "留意"), ("·", "看情况")):
        items = [p for p in prob if p[0] == tag]
        print(f"{tag} {head}（{len(items)}）")
        for i, (_, where, what, fix) in enumerate(items[:50], 1):
            print(f"  {i}. {where}　{what}\n     怎么改：{fix}")
        if len(items) > 50:
            print(f"  ……还有 {len(items) - 50} 条")
        print()
    scores = [r["score"] for r in recs]
    st = nps(scores)
    print(f"读到的评分：平均 {fp(mean_score(scores), 2)}，最低 {min(scores)}，最高 {max(scores)}，"
          f"NPS {fp(st['nps'])}" + ("（样本少，只当参考）" if st["small"] else ""))
    small = [f"{d}「{v}」{len(sc)} 份" for d, vals in group_stats(recs).items()
             for v, sc in vals.items() if len(sc) < SMALL_N]
    if small:
        print("样本不足 30 份的分组：" + "、".join(small[:12]) + ("……" if len(small) > 12 else ""))
    bad = sum(1 for p in prob if p[0] == "✘")
    print("\n先把 ✘ 改掉再跑 score。" if bad else "\n没有必须改的；可以跑 score 出统计表。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    rnd = random.Random(15)
    stores = [("浦东店", 4), ("徐汇店", 12), ("静安店", 0), ("虹桥店", -16)]
    prods = ["一对一咨询", "年度会员", "上门服务", "线上课程"]
    texts_hi = ["顾问很专业，讲解清楚", "整体满意，希望能有更多优惠", "环境不错，停车方便", ""]
    texts_mid = ["价格偏高一点", "流程有点复杂", "还行，没什么特别的", "等的时间有点长", ""]
    texts_lo = ["太贵了，不值这个价", "等了半小时还没人理", "快递太慢，包装也破了", "售后没人管，投诉两次没回复",
                "产品质量一般，用了两周就坏了", "顾问讲解说不清，问什么都答不上"]
    rows = []
    no = 0
    for m in (8, 9, 10):
        for day in range(1, 29, 2):
            for store, base in stores:
                if rnd.random() < 0.35:
                    continue
                no += 1
                mu = 8.3 + base / 10 + (m - 9) * 0.2
                score = max(0, min(10, int(round(rnd.gauss(mu, 1.9)))))
                if score >= 9:
                    t = rnd.choice(texts_hi)
                elif score >= 7:
                    t = rnd.choice(texts_mid)
                else:
                    t = rnd.choice(texts_lo)
                rows.append((f"Q{no:04d}", date(2026, m, day), store, rnd.choice(prods), score, t,
                             f"客户{no:03d}"))
    # 故意留的问题
    rows.append(("Q9001", date(2026, 10, 15), "浦东店", "年度会员", 12, "打错了，本来想打 10", "客户901"))
    rows.append(("Q9002", date(2026, 10, 16), "徐汇店", "线上课程", "很好", "评分写成文字了", "客户902"))
    rows.append(("Q0001", date(2026, 8, 1), "浦东店", "年度会员", 9, "", "客户001"))
    rows.append(("Q9003", "10月20日", "静安店", "上门服务", 7, "", "客户903"))
    rnd.shuffle(rows)

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "NPS问卷示例.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "NPS问卷示例.xlsx"
    out = hk.new_path(out)
    wb = Workbook()
    ws = wb.active
    ws.title = "问卷结果"
    head = ["问卷编号", "填写日期", "门店", "产品", "推荐度评分（0-10）", "开放题（还有什么想告诉我们的）", "客户"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
    for i, r in enumerate(rows, 2):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([11, 12, 10, 14, 14, 42, 10], 1):
        ws.column_dimensions[chr(64 + j)].width = w
    wb.save(str(out))
    print(f"已存：{out}（{len(rows)} 份答卷，2026-08 到 2026-10，4 个门店，数据是编的）")
    print("故意留了 4 处问题，用来试 check：")
    print("  1. Q9001 评分写成 12（超出 0–10）")
    print("  2. Q9002 评分写成「很好」（不是数字）")
    print("  3. Q0001 编号和前面一份重复")
    print("  4. Q9003 日期写成「10月20日」，没年份认不出")
    print(f"\n接着跑：check {out.name}　和　score {out.name}")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读问卷表、能写 NPS 统计 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("方差和区间用标准库 math 算，不需要 numpy / pandas；CSV 也能读。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="nps.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("score", help="算总体 NPS、按分组和按月对比、开放题分类、贬损者清单，出 Excel")
    c.add_argument("file")
    c.add_argument("--group", help="按哪几列分组，默认自动认（门店/产品/渠道/区域/部门/分组）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="不带文件：内置小例子自检算法；带文件：查问卷数据问题")
    c.add_argument("file", nargs="?")
    c = s.add_parser("sample", help="造一份 3 个月、4 个门店的问卷示例，故意留 4 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"score": cmd_score, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
