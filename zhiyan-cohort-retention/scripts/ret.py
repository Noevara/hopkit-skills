"""用户留存分析：读用户注册表（用户、注册日、渠道）和活跃/订单记录（用户、日期），
按注册日/周/月分同期群，算次日、7 日、30 日留存（第 N 天当天活跃，或 N 天内活跃），
周/月留存矩阵，按渠道对比，列流失用户名单；出留存矩阵 Excel（热力着色）和汇总。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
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

DISCLAIM = ("留存只按表里的注册日和活跃日期算：什么算「活跃」（登录、下单、付费）由你给的记录决定；"
            "观察期没满的同期群不进分母，最近几期的数字会随时间变化，结论要结合业务再看。")

DEFAULT_DAYS = (1, 7, 30)
CHURN_DAYS = 30
MAX_PERIODS = 12

USER_ALIASES = {
    "uid": ("用户", "用户id", "用户编号", "用户名", "会员号", "会员id", "会员编号", "客户id", "客户编号",
            "账号", "uid", "userid", "user", "手机号", "客户"),
    "reg": ("注册日", "注册日期", "注册时间", "首次下单日", "首单日期", "开户日期", "入会日期", "激活日期",
            "加入日期", "注册"),
    "chan": ("渠道", "来源渠道", "注册渠道", "获客渠道", "来源", "推广渠道", "渠道来源", "channel", "source"),
}
EVENT_ALIASES = {
    "uid": USER_ALIASES["uid"],
    "date": ("日期", "活跃日期", "登录日期", "访问日期", "下单日期", "订单日期", "交易日期", "时间",
             "活跃时间", "登录时间", "下单时间", "date"),
    "amt": ("金额", "订单金额", "实付金额", "消费金额", "支付金额"),
}
USER_ORDER = ["uid", "reg", "chan"]
EVENT_ORDER = ["uid", "date", "amt"]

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
    return s.replace("：", "").replace(":", "")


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


def find_header(rows, aliases, order, must):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        if not all(m in cols for m in must):
            continue
        sc = len(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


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
                out.append((name, rows[:300000]))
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


def pick(sheets, aliases, order, must, skip=None):
    best = None
    for name, rows in sheets:
        if name == skip:
            continue
        hrow, cols = find_header(rows, aliases, order, must)
        if hrow is None:
            continue
        if best is None or len(cols) > len(best[3]):
            best = (name, rows, hrow, cols)
    return best


# ---------- 核心计算（check 自检也走这里） ----------

def week_start(d):
    return d - timedelta(days=d.weekday())


def period_key(d, by):
    if by == "day":
        return d
    if by == "week":
        return week_start(d)
    return date(d.year, d.month, 1)


def period_add(p, k, by):
    if by == "day":
        return p + timedelta(days=k)
    if by == "week":
        return p + timedelta(days=7 * k)
    m = p.month - 1 + k
    return date(p.year + m // 12, m % 12 + 1, 1)


def period_label(p, by):
    if by == "day":
        return p.isoformat()
    if by == "week":
        return f"{p.isoformat()} 周"
    return f"{p.year}-{p.month:02d}"


def day_retention(users, acts, end, n, mode="exact"):
    """users: {uid: (reg, chan)}；acts: {uid: set(date)}。
    exact：第 N 天当天（注册日 + N）有活跃；within：第 1–N 天里任意一天有活跃。
    分母只算「注册日 + N ≤ 观察截止日」的用户。返回 (留存人数, 分母)。"""
    hit = base = 0
    for uid, (reg, _) in users.items():
        target = reg + timedelta(days=n)
        if target > end:
            continue
        base += 1
        days = acts.get(uid, ())
        if mode == "exact":
            ok = target in days
        else:
            ok = any(reg < d <= target for d in days)
        hit += ok
    return hit, base


def cohort_matrix(users, acts, end, by, periods):
    """同期群矩阵：行 = 注册所在的日/周/月，列 k = 注册后第 k 个日历周期里有活跃的人数。
    第 0 期 = 注册当期（注册即算一次）。周期还没开始的格子留空（None），没走完的标 partial。"""
    groups = {}
    for uid, (reg, _) in users.items():
        groups.setdefault(period_key(reg, by), []).append(uid)
    end_p = period_key(end, by)
    rows = []
    for p in sorted(groups):
        ids = groups[p]
        cells = []
        for k in range(periods + 1):
            pk = period_add(p, k, by)
            if pk > end_p:
                cells.append(None)
                continue
            nxt = period_add(p, k + 1, by)
            if k == 0:
                cnt = len(ids)
            else:
                cnt = sum(1 for u in ids if any(pk <= d < nxt for d in acts.get(u, ())))
            cells.append((cnt, pk == end_p and nxt - timedelta(days=1) > end))
        rows.append((p, len(ids), cells))
    return rows


def churn_list(users, acts, end, days):
    out = []
    for uid, (reg, chan) in users.items():
        ds = [d for d in acts.get(uid, ()) if d >= reg]
        last = max(ds) if ds else None
        ref = last or reg
        silent = (end - ref).days
        if silent < days:
            continue
        out.append({"uid": uid, "reg": reg, "chan": chan, "last": last, "silent": silent,
                    "n": len(set(ds)), "kind": "注册后从未活跃" if last is None else "已流失"})
    out.sort(key=lambda x: (-x["n"], x["silent"]))
    return out


def pct(h, b):
    return None if not b else h / b


def fp(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


# ---------- 读入 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f)
    prob = []
    ub = pick(sheets, USER_ALIASES, USER_ORDER, ("uid", "reg"))
    if getattr(a, "events", None):
        ef = hk.need_file(a.events, ".xlsx", ".xlsm", ".csv", ".xls")
        eb = pick(open_book(ef), EVENT_ALIASES, EVENT_ORDER, ("uid", "date"))
        esrc = ef.name
    else:
        eb = pick(sheets, EVENT_ALIASES, EVENT_ORDER, ("uid", "date"), skip=ub[0] if ub else None)
        esrc = f.name
    if eb is None:
        raise hk.UserError("没认出活跃/订单记录：要有「用户」和「日期」两列（可以放在同一个 Excel 的另一张表，"
                           "或用 --events 指定单独的文件）")

    # 活跃记录
    ename, erows, ehrow, ecols = eb
    acts, ev_n, bad_dates = {}, 0, []
    for i in range(ehrow + 1, len(erows)):
        r = erows[i] or []
        g = (lambda role: r[ecols[role]] if role in ecols and ecols[role] < len(r) else None)
        uid = cell_str(g("uid"))
        raw = g("date")
        if not uid and raw in (None, ""):
            continue
        d = parse_date(raw)
        if not uid:
            prob.append(("⚠", f"活跃表第 {i + 1} 行", "用户为空，跳过", "补上用户编号"))
            continue
        if d is None:
            bad_dates.append(i + 1)
            prob.append(("✘", f"活跃表第 {i + 1} 行", f"日期「{cell_str(raw)}」认不出，跳过",
                         "写成 2026-12-05 这样，带年份"))
            continue
        acts.setdefault(uid, set()).add(d)
        ev_n += 1

    # 用户表
    users = {}
    usrc = ""
    if ub is not None:
        uname, urows, uhrow, ucols = ub
        usrc = f"{f.name} · {uname}"
        seen = {}
        for i in range(uhrow + 1, len(urows)):
            r = urows[i] or []
            g = (lambda role: r[ucols[role]] if role in ucols and ucols[role] < len(r) else None)
            uid = cell_str(g("uid"))
            raw = g("reg")
            if not uid and raw in (None, ""):
                continue
            if not uid:
                prob.append(("⚠", f"用户表第 {i + 1} 行", "用户为空，跳过", "补上用户编号"))
                continue
            d = parse_date(raw)
            if d is None:
                prob.append(("✘", f"用户表第 {i + 1} 行", f"{uid} 的注册日「{cell_str(raw)}」认不出，跳过",
                             "写成 2026-12-05 这样，带年份"))
                continue
            chan = cell_str(g("chan")) or "未填"
            if uid in seen:
                prob.append(("✘", f"用户表第 {i + 1} 行", f"{uid} 重复（第 {seen[uid]} 行已出现），按较早的注册日算",
                             "一个用户只留一行"))
                if d < users[uid][0]:
                    users[uid] = (d, chan)
                continue
            seen[uid] = i + 1
            users[uid] = (d, chan)
            if chan == "未填" and "chan" in ucols:
                prob.append(("·", f"用户表第 {i + 1} 行", f"{uid} 渠道没填，按「未填」统计", "补上渠道"))
        if not users:
            raise hk.UserError("用户表认出来了，但一个用户也没读到：检查注册日是不是都空着")
    else:
        usrc = f"没有用户表，按每个用户第一次活跃的日期当注册日（来自 {esrc}）"
        for uid, ds in acts.items():
            first = min(ds)
            users[uid] = (first, "未填")
            ds.discard(first)  # 第一次活跃就是「注册」，不再算留存

    for uid, ds in acts.items():
        if uid not in users:
            continue
        early = sorted(d for d in ds if d < users[uid][0])
        if early:
            prob.append(("⚠", f"用户 {uid}", f"有 {len(early)} 条活跃早于注册日 {users[uid][0]}（最早 {early[0]}），不算留存",
                         "核对注册日是否填错"))
    unknown = sorted(u for u in acts if u not in users)
    if unknown:
        prob.append(("⚠", "活跃表", f"{len(unknown)} 个用户不在用户表里（如 {'、'.join(unknown[:5])}），不参与统计",
                     "把他们补进用户表，或核对编号写法（前导 0、空格）"))

    all_d = [d for ds in acts.values() for d in ds] + [v[0] for v in users.values()]
    if getattr(a, "today", None):
        end = parse_date(a.today)
        if end is None:
            raise hk.UserError("--today 要写成 2026-12-05 这样")
    else:
        end = max(all_d)
    meta = {"file": f.name, "usrc": usrc, "esrc": f"{esrc} · {ename}", "events": ev_n, "end": end}
    return users, acts, prob, meta


# ---------- Excel ----------

def heat(p):
    """0 → 白，1 → 绿（63BE7B）"""
    if p is None:
        return None
    p = max(0.0, min(1.0, p))
    c = [int(255 + (t - 255) * p) for t in (0x63, 0xBE, 0x7B)]
    return "%02X%02X%02X" % tuple(c)


def write_xlsx(out, users, acts, meta, a, days, churn_days):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    hf = PatternFill("solid", fgColor="DCE6F1")
    grey = PatternFill("solid", fgColor="EDEDED")
    bold = Font(bold=True)
    end = meta["end"]

    def header(ws, r, heads, widths=None):
        for j, h in enumerate(heads, 1):
            c = ws.cell(r, j, h)
            c.font = bold
            c.fill = hf
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        for j, w in enumerate(widths or [], 1):
            ws.column_dimensions[get_column_letter(j)].width = w

    wb = Workbook()
    ws = wb.active
    ws.title = "汇总"
    ws["A1"] = f"用户留存分析（观察截止 {end.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = f"用户来源：{meta['usrc']}；活跃记录：{meta['esrc']}，{meta['events']} 条"
    ws["A3"] = ("口径：第 N 天留存 = 注册日 + N 天当天有活跃的人数 ÷ 已满 N 天的注册人数；"
                "N 天内留存 = 第 1–N 天里任意一天有活跃。注册当天的活跃不算留存。")
    header(ws, 5, ["指标", "第 N 天当天留存", "留存人数", "分母（已满 N 天）", "N 天内留存", "N 天内人数"],
           [16, 16, 10, 16, 14, 12])
    r = 6
    summary = []
    for n in days:
        h, b = day_retention(users, acts, end, n, "exact")
        h2, b2 = day_retention(users, acts, end, n, "within")
        summary.append((n, h, b, h2, b2))
        name = "次日留存" if n == 1 else f"{n} 日留存"
        vals = [name, pct(h, b) if b else "未满期", h, b, pct(h2, b2) if b2 else "未满期", h2]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (2, 5) and isinstance(v, float):
                c.number_format = "0.0%"
                c.fill = PatternFill("solid", fgColor=heat(v))
        r += 1
    r += 1
    ws.cell(r, 1, "注册用户").font = bold
    ws.cell(r, 2, len(users))
    ws.cell(r + 1, 1, "有过活跃").font = bold
    ws.cell(r + 1, 2, sum(1 for u in users if any(d > users[u][0] for d in acts.get(u, ()))))
    ws.cell(r + 2, 1, f"流失（≥{churn_days} 天没来）").font = bold
    ch = churn_list(users, acts, end, churn_days)
    ws.cell(r + 2, 2, len(ch))
    ws.cell(r + 4, 1, DISCLAIM)

    # 留存矩阵（% + 人数）
    for by in a.by:
        rows = cohort_matrix(users, acts, end, by, a.periods)
        unit = {"day": "天", "week": "周", "month": "月"}[by]
        for kind in ("留存率", "人数"):
            w = wb.create_sheet(f"{unit}留存{'矩阵' if kind == '留存率' else '人数'}")
            w["A1"] = (f"按注册{unit}分同期群：第 k {unit} = 注册后第 k 个自然{unit}里有活跃的人"
                       f"{'占比' if kind == '留存率' else '数'}；第 0 {unit}是注册当{unit}；"
                       f"灰色斜体 = 这一{unit}还没走完，数字还会涨")
            heads = ["同期群", "注册人数"] + [f"第{k}{unit}" for k in range(a.periods + 1)]
            header(w, 2, heads, [16, 10] + [8] * (a.periods + 1))
            for i, (p, size, cells) in enumerate(rows, 3):
                w.cell(i, 1, period_label(p, by))
                w.cell(i, 2, size)
                for k, cell in enumerate(cells):
                    if cell is None:
                        continue
                    cnt, partial = cell
                    c = w.cell(i, 3 + k)
                    if kind == "留存率":
                        v = cnt / size if size else 0
                        c.value = v
                        c.number_format = "0.0%"
                        c.fill = PatternFill("solid", fgColor=heat(v))
                    else:
                        c.value = cnt
                    if partial:
                        c.font = Font(italic=True, color="808080")
            # 加权平均行
            i = len(rows) + 3
            w.cell(i, 1, "加权平均").font = bold
            w.cell(i, 2, sum(s for _, s, _ in rows))
            for k in range(a.periods + 1):
                tot = sum(size for _, size, cells in rows if cells[k] is not None and not cells[k][1])
                hit = sum(cells[k][0] for _, size, cells in rows if cells[k] is not None and not cells[k][1])
                if tot:
                    c = w.cell(i, 3 + k, hit / tot if kind == "留存率" else hit)
                    c.font = bold
                    if kind == "留存率":
                        c.number_format = "0.0%"
                        c.fill = PatternFill("solid", fgColor=heat(hit / tot))
            w.freeze_panes = "C3"

    # 按渠道
    w = wb.create_sheet("按渠道")
    w["A1"] = "按渠道看第 N 天当天留存（分母是该渠道里已满 N 天的人）；样本少于 30 人的渠道数字波动大"
    heads = ["渠道", "注册人数"]
    for n in days:
        heads += [f"{n}日留存", f"{n}日分母"]
    heads.append("备注")
    header(w, 2, heads, [14, 10] + [10, 9] * len(days) + [16])
    chans = {}
    for uid, (reg, chan) in users.items():
        chans.setdefault(chan, {})[uid] = (reg, chan)
    chan_rows = []
    for chan, us in sorted(chans.items(), key=lambda x: -len(x[1])):
        row = [chan, len(us)]
        for n in days:
            h, b = day_retention(us, acts, end, n, "exact")
            row += [pct(h, b), b]
        row.append("样本少" if len(us) < 30 else "")
        chan_rows.append(row)
    for i, row in enumerate(chan_rows, 3):
        for j, v in enumerate(row, 1):
            c = w.cell(i, j, "未满期" if (v is None and j > 2) else v)
            if isinstance(v, float):
                c.number_format = "0.0%"
                c.fill = PatternFill("solid", fgColor=heat(v))

    # 流失名单
    w = wb.create_sheet("流失名单")
    w["A1"] = (f"截至 {end.isoformat()} 已经 ≥{churn_days} 天没有活跃的用户（注册后从未活跃的按注册日算）；"
               "活跃过的次数多、刚流失的排前面，最值得召回")
    header(w, 2, ["用户", "注册日", "渠道", "最后活跃", "沉默天数", "活跃天数", "类型", "召回方式", "召回结果"],
           [14, 12, 12, 12, 10, 10, 14, 14, 14])
    for i, d in enumerate(ch, 3):
        vals = [d["uid"], d["reg"], d["chan"], d["last"] or "—", d["silent"], d["n"], d["kind"]]
        for j, v in enumerate(vals, 1):
            c = w.cell(i, j, v)
            if isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
            if d["kind"] == "注册后从未活跃":
                c.fill = grey
    w.freeze_panes = "B3"

    wb.save(str(out))
    return summary, ch, chan_rows


# ---------- 命令 ----------

def parse_days(s):
    try:
        ds = sorted({int(x) for x in re.split(r"[,，\s]+", s.strip()) if x})
    except ValueError:
        raise hk.UserError("--days 写成 1,7,30 这样")
    if not ds or any(d < 1 or d > 365 for d in ds):
        raise hk.UserError("--days 每个数要在 1–365 之间")
    return ds


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n):
    s = str(s)
    return s + " " * max(n - dw(s), 0)


def cmd_analyze(a):
    users, acts, prob, meta = load(a)
    days = parse_days(a.days)
    a.by = ["week", "month"] if a.by == "both" else [a.by]
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(out_dir / "留存分析.xlsx")
    summary, ch, chan_rows = write_xlsx(out, users, acts, meta, a, days, a.churn)

    print(f"读表：{meta['file']}　用户 {len(users)} 个，活跃记录 {meta['events']} 条，观察截止 {meta['end']}")
    print(f"  用户来源：{meta['usrc']}")
    print(f"  活跃记录：{meta['esrc']}")
    print("\n一、N 日留存（第 N 天当天活跃 ／ N 天内活跃）")
    for n, h, b, h2, b2 in summary:
        name = "次日" if n == 1 else f"{n} 日"
        if b:
            print(f"  {pad(name, 6)} 当天 {fp(pct(h, b)):>6}（{h}/{b}）　N 天内 {fp(pct(h2, b2)):>6}（{h2}/{b2}）")
        else:
            print(f"  {pad(name, 6)} 未满期：还没有用户注册满 {n} 天")
    print("\n二、按渠道（第 N 天当天留存）")
    for row in chan_rows:
        bits = [f"{n}日 {'未满期' if row[2 + 2 * k] is None else fp(row[2 + 2 * k])}" for k, n in enumerate(days)]
        print(f"  {pad(row[0], 12)} {row[1]:>5} 人　" + "　".join(bits) + (f"　{row[-1]}" if row[-1] else ""))
    print(f"\n三、流失：≥{a.churn} 天没来的 {len(ch)} 人（其中注册后从未活跃 "
          f"{sum(1 for d in ch if d['kind'] == '注册后从未活跃')} 人）")
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条" + ("（跑 check 文件名 看明细）" if prob else ""))
    print(f"\n已生成：{out}")
    sheets = "、".join(("周" if b == "week" else "月" if b == "month" else "天") + "留存矩阵、"
                      + ("周" if b == "week" else "月" if b == "month" else "天") + "留存人数" for b in a.by)
    print(f"  表：汇总、{sheets}、按渠道、流失名单（热力着色：越绿留存越高）")
    print("\n" + DISCLAIM)
    return 0


def selftest():
    d = date
    users = {"A": (d(2026, 1, 1), "x"), "B": (d(2026, 1, 1), "x"), "C": (d(2026, 1, 1), "y")}
    acts = {"A": {d(2026, 1, 2), d(2026, 1, 8)}, "B": {d(2026, 1, 2)}}
    end = d(2026, 1, 8)
    cases = []

    def eq(name, got, want):
        ok = got == want if not isinstance(want, float) else abs(got - want) < 1e-9
        cases.append(ok)
        print(f"  {'✔' if ok else '✘'} {name}：得到 {got}，应为 {want}")

    print("算例 1：A、B、C 三人 1 月 1 日注册；A 在 1/2、1/8 活跃，B 在 1/2 活跃，C 没来；截止 1/8")
    eq("次日留存（第 1 天当天）", day_retention(users, acts, end, 1), (2, 3))
    eq("次日留存率", fp(pct(*day_retention(users, acts, end, 1))), "66.7%")
    eq("7 日留存（第 7 天当天 = 1/8）", day_retention(users, acts, end, 7), (1, 3))
    eq("7 日留存率", fp(pct(*day_retention(users, acts, end, 7))), "33.3%")
    eq("7 天内留存（1/2–1/8 任一天）", day_retention(users, acts, end, 7, "within"), (2, 3))
    eq("30 日留存：没人满 30 天，分母为 0", day_retention(users, acts, end, 30), (0, 0))
    eq("截止到 1/7 时 7 日留存还未满期", day_retention(users, acts, d(2026, 1, 7), 7), (0, 0))

    print("算例 2：注册当天的活跃不算留存；早于注册日的活跃不算")
    u2 = {"D": (d(2026, 3, 10), "x")}
    eq("只在注册当天活跃 → 次日留存 0/1", day_retention(u2, {"D": {d(2026, 3, 10)}}, d(2026, 3, 20), 1), (0, 1))
    eq("只在注册前一天活跃 → 7 天内 0/1", day_retention(u2, {"D": {d(2026, 3, 9)}}, d(2026, 3, 20), 7, "within"),
       (0, 1))

    print("算例 3：周矩阵（2026-01-05 周一）")
    u3 = {"E": (d(2026, 1, 5), "x"), "F": (d(2026, 1, 11), "x"), "G": (d(2026, 1, 12), "x")}
    a3 = {"E": {d(2026, 1, 13)}, "F": {d(2026, 1, 20)}, "G": {d(2026, 1, 13)}}
    m = cohort_matrix(u3, a3, d(2026, 1, 21), "week", 3)
    eq("同期群数", len(m), 2)
    eq("1/5 周：注册 2 人", m[0][1], 2)
    eq("1/5 周第 1 周（1/12–1/18）活跃 1 人（E）", m[0][2][1][0], 1)
    eq("1/5 周第 2 周（1/19–1/25）活跃 1 人（F），这周没走完", m[0][2][2], (1, True))
    eq("1/5 周第 3 周还没开始 → 空", m[0][2][3], None)
    eq("1/12 周第 0 周 = 注册人数 1", m[1][2][0][0], 1)

    print("算例 4：月矩阵跨年")
    eq("2026-11 + 2 个月 = 2027-01", period_add(d(2026, 11, 1), 2, "month"), d(2027, 1, 1))

    print("算例 5：流失名单（截止 1/8，沉默 ≥5 天）")
    ch = churn_list(users, acts, end, 5)
    eq("流失人数（B 最后 1/2 沉默 6 天、C 从未活跃沉默 7 天）", sorted(x["uid"] for x in ch), ["B", "C"])
    eq("C 的类型", [x["kind"] for x in ch if x["uid"] == "C"][0], "注册后从未活跃")

    ok = all(cases)
    print(f"\n{sum(cases)}/{len(cases)} 项通过。" + ("结论：计算引擎正常。" if ok else "结论：有算错的，别用，先查脚本。"))
    return 0 if ok else 2


def cmd_check(a):
    if not a.file:
        print("不带文件：用内置小例子自检留存算法\n")
        return selftest()
    users, acts, prob, meta = load(a)
    print(f"留存数据检查：{meta['file']}　用户 {len(users)} 个，活跃记录 {meta['events']} 条，观察截止 {meta['end']}")
    print(f"  用户来源：{meta['usrc']}")
    print(f"  活跃记录：{meta['esrc']}\n")
    for tag, head in (("✘", "必须改：会少算或错算"), ("⚠", "留意"), ("·", "看情况")):
        items = [p for p in prob if p[0] == tag]
        print(f"{tag} {head}（{len(items)}）")
        for i, (_, where, what, fix) in enumerate(items[:50], 1):
            print(f"  {i}. {where}　{what}\n     怎么改：{fix}")
        if len(items) > 50:
            print(f"  ……还有 {len(items) - 50} 条")
        print()
    bad = sum(1 for p in prob if p[0] == "✘")
    print("先把 ✘ 改掉再跑 analyze。" if bad else "没有必须改的；可以跑 analyze。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    rnd = random.Random(15)
    start = date(2026, 9, 1)
    end = date(2026, 11, 30)
    chans = [("应用商店", 0.42, 0.40), ("信息流广告", 0.28, 0.22), ("朋友推荐", 0.18, 0.55), ("搜索", 0.12, 0.35)]
    users, events = [], []
    n = 0
    day = start
    while day <= end:
        for _ in range(rnd.choice((1, 2, 2, 3, 3, 4))):
            n += 1
            r = rnd.random()
            acc = 0
            for name, share, base in chans:
                acc += share
                if r <= acc:
                    break
            uid = f"U{n:04d}"
            users.append((uid, day, name))
            # 活跃概率随天数衰减
            for k in range(1, (end - day).days + 1):
                p = base * (0.62 if k == 1 else 0.9 / (1 + 0.12 * k))
                if rnd.random() < p:
                    events.append((uid, day + timedelta(days=k), rnd.choice(("登录", "登录", "下单"))))
        day += timedelta(days=1)
    rnd.shuffle(events)
    events.sort(key=lambda x: x[1])
    # 故意留的问题
    users.append((users[5][0], users[5][1] + timedelta(days=3), users[5][2]))       # 用户重复
    events.append((users[10][0], users[10][1] - timedelta(days=2), "登录"))          # 早于注册
    events.append(("U9999", date(2026, 10, 8), "登录"))                             # 不在用户表
    events.append((users[20][0], "10月8日", "登录"))                                  # 日期没年份

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "用户留存示例.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "用户留存示例.xlsx"
    out = hk.new_path(out)
    wb = Workbook()
    hf = PatternFill("solid", fgColor="DCE6F1")
    ws = wb.active
    ws.title = "用户"
    for j, h in enumerate(["用户ID", "注册日期", "渠道"], 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = hf
    for i, (u, d, ch) in enumerate(users, 2):
        ws.cell(i, 1, u)
        ws.cell(i, 2, d).number_format = "yyyy-mm-dd"
        ws.cell(i, 3, ch)
    ws.column_dimensions["B"].width = 12
    ws2 = wb.create_sheet("活跃记录")
    for j, h in enumerate(["用户ID", "活跃日期", "行为"], 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = hf
    for i, (u, d, act) in enumerate(events, 2):
        ws2.cell(i, 1, u)
        c = ws2.cell(i, 2, d)
        if isinstance(d, date):
            c.number_format = "yyyy-mm-dd"
        ws2.cell(i, 3, act)
    ws2.column_dimensions["B"].width = 12
    wb.save(str(out))
    print(f"已存：{out}（两张表：用户 {len(users)} 行、活跃记录 {len(events)} 行，2026-09-01 到 2026-11-30，数据是编的）")
    print("故意留了 4 处问题，用来试 check：")
    print(f"  1. {users[5][0]} 在用户表里出现两次")
    print(f"  2. {users[10][0]} 有一条活跃早于注册日")
    print("  3. U9999 有活跃记录但不在用户表")
    print(f"  4. {users[20][0]} 有一条活跃日期写成「10月8日」，没年份认不出")
    print(f"\n接着跑：check {out.name}　和　analyze {out.name}")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读用户表和活跃记录、能写留存矩阵 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("只用标准库算留存，不需要 numpy / pandas；CSV 也能读。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ret.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("analyze", help="算 N 日留存、同期群矩阵、按渠道对比、流失名单，出 Excel")
    c.add_argument("file", help="用户表（可以和活跃记录放在同一个 Excel 的两张表里）")
    c.add_argument("--events", help="活跃/订单记录在单独的文件里时指定")
    c.add_argument("--by", choices=("day", "week", "month", "both"), default="both", help="同期群按天/周/月（默认周和月都出）")
    c.add_argument("--days", default="1,7,30", help="算哪几个 N 日留存，默认 1,7,30")
    c.add_argument("--periods", type=int, default=MAX_PERIODS, help="矩阵往后看几期，默认 12")
    c.add_argument("--churn", type=int, default=CHURN_DAYS, help="多少天没来算流失，默认 30")
    c.add_argument("--today", help="观察截止日（默认取数据里最晚的日期）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="不带文件：内置小例子自检算法；带文件：查数据问题")
    c.add_argument("file", nargs="?")
    c.add_argument("--events")
    c.add_argument("--today")
    c = s.add_parser("sample", help="造一份 3 个月的用户表 + 活跃记录示例，故意留 4 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"analyze": cmd_analyze, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
