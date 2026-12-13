"""保函台账：读保函清单（编号、类型、受益人、金额、开立日、到期日、状态、退回日、关联合同、合同金额），
算剩余天数和到期分档（30 天 / 60 天），按类型、受益人、合同汇总，算未退回保函占用的额度，
标即将到期、已过期未退回、比例超上限；出台账 Excel 和到期提醒 .ics。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import hashlib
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

DISCLAIM = ("保函台账只按表里的金额、开立日、到期日和状态算：状态和退回日以银行回单、保函原件为准，"
            "额度占用是资金和授信的参考口径，实际以银行授信台账为准。")

WARN_DAYS = (30, 60)      # 到期分档：30 天内、60 天内
REMIND_DAYS = (30, 7)     # 日历提醒：到期前 30 天、7 天
MAX_RATIO = 0.30          # 保函金额 ÷ 合同金额 的上限

# ---------- 表头 ----------

ALIASES = {
    "no": ("保函编号", "编号", "保函号", "单号", "保函代码", "序号"),
    "type": ("类型", "保函类型", "种类", "类别", "保函种类"),
    "benef": ("受益人", "受益人名称", "对方单位", "接收方", "招标人", "业主", "被担保人"),
    "amount": ("金额", "保函金额", "担保金额", "担保额", "额度", "金额（元）", "保函金额（元）"),
    "open": ("开立日", "开立日期", "开具日期", "签发日期", "出具日期", "开立时间"),
    "due": ("到期日", "到期日期", "有效期至", "截止日期", "失效日期", "到期时间", "有效期"),
    "status": ("状态", "保函状态", "当前状态", "是否退回"),
    "back": ("退回日", "退回日期", "退还日期", "注销日期", "解除日期", "退回时间"),
    "contract": ("关联合同", "合同号", "合同编号", "对应合同", "所属合同", "项目合同", "合同"),
    "camount": ("合同金额", "合同额", "合同总金额", "合同价", "合同金额（元）"),
    "bank": ("开立银行", "银行", "出具银行", "担保银行"),
    "note": ("备注", "说明", "备注说明"),
}
ORDER = ["no", "type", "benef", "amount", "open", "due", "status", "back", "contract", "camount",
         "bank", "note"]
NAME = {"no": "编号", "type": "类型", "benef": "受益人", "amount": "金额", "open": "开立日",
        "due": "到期日", "status": "状态", "back": "退回日", "contract": "关联合同",
        "camount": "合同金额", "bank": "开立银行", "note": "备注"}

ST_RELEASED = ("已退回", "已退还", "已退", "退回", "已返还", "已解除", "已注销", "已退回原件")
ST_CANCELLED = ("已撤销", "已作废", "作废", "已终止", "已撤")
ST_ACTIVE = ("在保", "有效", "未退回", "执行中", "正常", "已开立", "存续", "已到期", "已过期", "在有效期")

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def cell_text(v):
    if v is None or isinstance(v, bool):
        return "" if v is None else str(v)
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.isoformat()
    return str(v).strip()


def detect_columns(headers, aliases=ALIASES, order=ORDER):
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


def score(cols):
    return (len(cols) + (4 if "due" in cols else 0) + (4 if "amount" in cols else 0)
            + (3 if "no" in cols else 0) + (2 if "type" in cols else 0)
            + (1 if "status" in cols else 0))


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r)
        sc = score(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        import csv
        import io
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


# ---------- 日期和数字 ----------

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
    s = str(v).strip()
    m = DATE_RE.search(s)
    if not m:
        return None
    try:
        if m.group("y4"):
            return date(int(m.group("y4")), int(m.group("m4")), int(m.group("d4")))
        if m.group("y8"):
            return date(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")))
    except ValueError:
        return None
    return None


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("（", "(").replace("）", ")").replace("%", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    s = s.replace("元", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def fmt_d(d):
    return "" if d is None else d.isoformat()


def wan(x):
    """金额按万元说：1500000 → 150 万"""
    if x is None:
        return "—"
    s = f"{x / 10000:,.2f}".rstrip("0").rstrip(".")
    return f"{s} 万"


def pct(x):
    return "—" if x is None else f"{x * 100:.1f}%"


def type_of(s):
    t = norm(s)
    if not t:
        return "未填"
    if "投标" in t:
        return "投标"
    if "履约" in t:
        return "履约"
    if "预付" in t:
        return "预付款"
    if "质量" in t or "质保" in t or "维修" in t:
        return "质量"
    return cell_text(s)


def status_of(s):
    t = norm(s)
    if not t:
        return "active", ""
    if t in ST_RELEASED:
        return "released", ""
    if t in ST_CANCELLED:
        return "cancelled", ""
    if t in ST_ACTIVE:
        return "active", ""
    if "未退回" in t or "尚未退回" in t or "未撤销" in t:
        return "active", ""
    if len(t) <= 6:            # 状态一般就几个字；一长串话不当状态认，免得「曾经退回」被当成已退回
        for k in ST_RELEASED:
            if k in t:
                return "released", ""
        for k in ST_CANCELLED:
            if k in t:
                return "cancelled", ""
        for k in ("在保", "有效", "执行中", "已开立"):
            if k in t:
                return "active", ""
    return "active", f"状态「{cell_text(s)}」认不出，按在保算（占用额度）"


# ---------- 解析 ----------

def parse_list(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        vals = [cell_text(g(r)) for r in ORDER]
        if not any(vals):
            continue
        out.append({
            "row": i + 1, "no": cell_text(g("no")), "type": cell_text(g("type")),
            "benef": cell_text(g("benef")), "amount": to_num(g("amount")),
            "open": parse_date(g("open")), "due": parse_date(g("due")),
            "status": cell_text(g("status")), "back": parse_date(g("back")),
            "contract": cell_text(g("contract")), "camount": to_num(g("camount")),
            "bank": cell_text(g("bank")), "note": cell_text(g("note")),
            "due_raw": g("due"), "amount_raw": g("amount"),
        })
    return out


# ---------- 计算 ----------

def analyze(rows, today, warn=WARN_DAYS, max_ratio=MAX_RATIO):
    issues = []

    def add(lv, typ, where, desc, fix):
        issues.append({"lv": lv, "type": typ, "where": where, "desc": desc, "fix": fix})

    rs = [dict(x) for x in rows]
    w1, w2 = sorted(warn)

    seen = {}
    for r in rs:
        r["kind"], hint = status_of(r.get("status"))
        r["type"] = type_of(r.get("type"))
        k = norm(r.get("no"))
        if k and k in seen:
            add("⚠", "编号重复", f"第 {r['row']} 行",
                f"编号「{r['no']}」在第 {seen[k]['row']} 行已经出现过，两笔都会被统计",
                "确认是不是复制粘贴重复了：重复的那行删掉；确实是两张不同保函就改成不同编号")
        elif k:
            seen[k] = r
        if hint:
            add("⚠", "状态认不出", f"第 {r['row']} 行（{r.get('no') or '—'}）", hint,
                "状态写 在保 / 已退回 / 已撤销；退回的填上退回日")
        if r.get("no") == "":
            add("⚠", "没填编号", f"第 {r['row']} 行", "编号空着，台账里不好对账", "补上保函编号")

    for r in rs:
        left = (r["due"] - today).days if r.get("due") else None
        r["left"] = left
        if r.get("due") is None:
            r["stage"] = "到期日缺失"
            add("✘", "到期日填不出", f"第 {r['row']} 行（{r.get('no') or '—'}）",
                f"到期日「{cell_text(r.get('due_raw'))}」认不出，算不了剩余天数",
                "写成 2026-12-31、2026/12/31、2026年12月31日 都行，要带年份")
        elif r.get("open") and r["due"] < r["open"]:
            r["stage"] = "日期倒挂"
            add("✘", "到期日早于开立日", f"第 {r['row']} 行（{r.get('no') or '—'}）",
                f"开立 {fmt_d(r['open'])}，到期 {fmt_d(r['due'])}，到期日比开立日还早",
                "核对是不是把开立日和到期日写反了；改对之前这一笔的剩余天数不可信")
        elif r["kind"] == "released":
            r["stage"] = "已退回"
        elif r["kind"] == "cancelled":
            r["stage"] = "已撤销"
        elif left < 0:
            r["stage"] = "已过期未退回"
        elif left <= w1:
            r["stage"] = f"{w1} 天内到期"
        elif left <= w2:
            r["stage"] = f"{w2} 天内到期"
        else:
            r["stage"] = "正常"

        r["occupied"] = (r["kind"] == "active" and r.get("due") is not None
                         and r.get("amount") is not None and r["amount"] > 0)
        if r.get("amount") is None:
            add("✘", "金额填不出", f"第 {r['row']} 行（{r.get('no') or '—'}）",
                f"金额「{cell_text(r.get('amount_raw'))}」不是数字，这一笔不算占用额度",
                "金额写数字（元），写成 50万 也行；别带币种符号以外的文字")
        elif r["amount"] <= 0:
            add("✘", "金额不是正数", f"第 {r['row']} 行（{r.get('no') or '—'}）",
                f"金额 {r['amount']:,.0f} 不是正数，这一笔不算占用额度",
                "保函金额写正数；退回或撤销的改状态，不要把金额写成 0")

        if r.get("open") is None and r.get("due") is not None:
            add("⚠", "没填开立日", f"第 {r['row']} 行（{r.get('no') or '—'}）",
                "没有开立日就算不了保函期限，也查不出日期倒挂", "补上开立日（银行出函那天）")

        if r["kind"] == "released" and r.get("back") is None:
            add("⚠", "已退回没填退回日", f"第 {r['row']} 行（{r.get('no') or '—'}）",
                "状态是已退回，但没有退回日，没法算这笔额度是什么时候释放的",
                "补上银行退回原件或解冻保证金的日期")
        if r.get("back") and r.get("open") and r["back"] < r["open"]:
            add("⚠", "退回日早于开立日", f"第 {r['row']} 行（{r.get('no') or '—'}）",
                f"退回 {fmt_d(r['back'])}，开立 {fmt_d(r['open'])}，日期对不上",
                "核对退回日和开立日")

        if r["occupied"] and left is not None and left < 0:
            add("⚠", "已过期未退回", f"第 {r['row']} 行（{r.get('no') or '—'}）",
                f"到期 {fmt_d(r['due'])}，已经过了 {-left} 天还没退回，额度一直被占着",
                "尽快找银行办退回或延期；办延期就把到期日改成新的到期日")
        elif r["occupied"] and left is not None and 0 <= left <= w1:
            add("⚠", f"{w1} 天内到期", f"第 {r['row']} 行（{r.get('no') or '—'}）",
                f"还剩 {left} 天到期（{fmt_d(r['due'])}），要提前决定退不退回、续不续期",
                "提前 1～2 周联系银行和受益人，别等到期当天才办")

        if r.get("benef") == "" and r["occupied"]:
            add("⚠", "没填受益人", f"第 {r['row']} 行（{r.get('no') or '—'}）",
                "受益人空着，按受益人汇总时归到「（没填受益人）」", "补上受益人")

        r["ratio"] = None
        if r.get("amount") is not None and r.get("camount"):
            r["ratio"] = r["amount"] / r["camount"]
            if r["occupied"] and r["ratio"] > max_ratio + 1e-9:
                add("⚠", "保函比例超上限", f"第 {r['row']} 行（{r.get('no') or '—'}）",
                    f"保函 {wan(r['amount'])} ÷ 合同 {wan(r['camount'])} = {pct(r['ratio'])}，"
                    f"超过 {max_ratio * 100:.0f}% 的上限",
                    "核对合同约定的保函比例；比例确实这么高就调高 --max-ratio，别按默认值下结论")

    active = [r for r in rs if r["occupied"]]
    released = [r for r in rs if r["kind"] == "released"]
    cancelled = [r for r in rs if r["kind"] == "cancelled"]
    total_amt = sum(r["amount"] or 0 for r in rs)
    active_amt = sum(r["amount"] or 0 for r in active)

    by_type = {}
    for r in rs:
        t = by_type.setdefault(r["type"], {"n": 0, "amt": 0.0, "an": 0, "aamt": 0.0})
        t["n"] += 1
        t["amt"] += r["amount"] or 0
        if r["occupied"]:
            t["an"] += 1
            t["aamt"] += r["amount"] or 0

    by_benef = {}
    for r in rs:
        b = by_benef.setdefault(r.get("benef") or "（没填受益人）",
                                {"n": 0, "amt": 0.0, "an": 0, "aamt": 0.0, "next": None})
        b["n"] += 1
        b["amt"] += r["amount"] or 0
        if r["occupied"]:
            b["an"] += 1
            b["aamt"] += r["amount"] or 0
        if r["occupied"] and r.get("due") and (b["next"] is None or r["due"] < b["next"]):
            b["next"] = r["due"]

    by_contract = {}
    for r in rs:
        c = r.get("contract")
        if not c:
            continue
        d = by_contract.setdefault(c, {"camount": None, "rows": [], "an": 0, "aamt": 0.0, "n": 0})
        d["n"] += 1
        d["rows"].append(r)
        if r.get("camount") is not None:
            if d["camount"] is None:
                d["camount"] = r["camount"]
            elif abs(d["camount"] - r["camount"]) > 1e-6:
                add("⚠", "同一合同金额不一致", f"第 {r['row']} 行（{r.get('no') or '—'}）",
                    f"合同 {c} 的金额这里写 {wan(r['camount'])}，前面写 {wan(d['camount'])}",
                    "同一个合同只留一个合同金额，多了会让比例算不准")
        if r["occupied"]:
            d["an"] += 1
            d["aamt"] += r["amount"] or 0
    for c, d in by_contract.items():
        d["ratio"] = (d["aamt"] / d["camount"]) if d["camount"] else None
        d["over"] = bool(d["ratio"] is not None and d["ratio"] > max_ratio + 1e-9)

    stages = {}
    for r in rs:
        stages[r["stage"]] = stages.get(r["stage"], 0) + 1

    return {
        "rows": rs, "issues": issues, "today": today, "warn": (w1, w2),
        "max_ratio": max_ratio, "active": active, "released": released,
        "cancelled": cancelled, "total_amt": total_amt, "active_amt": active_amt,
        "released_amt": sum(r["amount"] or 0 for r in released),
        "cancelled_amt": sum(r["amount"] or 0 for r in cancelled),
        "by_type": by_type, "by_benef": by_benef, "by_contract": by_contract,
        "stages": stages,
    }


# ---------- 打印 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+", str(v)))))
                       for i, v in enumerate(r)))


# ---------- 日历 ----------

def ics_esc(s):
    return (str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n"))


def ics_fold(line):
    if len(line.encode("utf-8")) <= 75:
        return line
    out, cur, n = [], "", 0
    for ch in line:
        bl = len(ch.encode("utf-8"))
        if n + bl > 73:
            out.append(cur)
            cur, n = "", 1
        cur += ch
        n += bl
    out.append(cur)
    return "\r\n ".join(out)


def ics_uid(kind, no, day):
    raw = f"{kind}|{no}|{day.isoformat()}"
    return hashlib.md5(raw.encode("utf-8")).hexdigest()[:24] + "@hopkit"


def write_ics(out, events, calname="保函到期提醒"):
    stamp = datetime.now().strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Hopkit//保函到期 提醒//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", f"X-WR-CALNAME:{ics_esc(calname)}"]
    seen = set()
    for ev in events:
        d = ev["date"]
        uid = ics_uid(ev["kind"], ev["no"], d)
        if uid in seen:
            continue
        seen.add(uid)
        lines += [
            "BEGIN:VEVENT",
            f"UID:{uid}",
            f"DTSTAMP:{stamp}",
            f"DTSTART;VALUE=DATE:{d.strftime('%Y%m%d')}",
            f"DTEND;VALUE=DATE:{(d + timedelta(days=1)).strftime('%Y%m%d')}",
            f"SUMMARY:{ics_esc(ev['summary'])}",
            f"DESCRIPTION:{ics_esc(ev['desc'])}",
            f"CATEGORIES:{ics_esc(ev['kind'])}",
            "TRANSP:TRANSPARENT",
            "BEGIN:VALARM",
            "ACTION:DISPLAY",
            "TRIGGER:PT9H",
            f"DESCRIPTION:{ics_esc(ev['summary'])}",
            "END:VALARM",
            "END:VEVENT",
        ]
    lines.append("END:VCALENDAR")
    out.write_bytes(("\r\n".join(ics_fold(x) for x in lines) + "\r\n").encode("utf-8"))


def build_events(rows, today, remind=REMIND_DAYS):
    ev = []
    for r in rows:
        if not r["occupied"] or r.get("due") is None:
            continue
        left = r["left"]
        if left is None or left < 0:
            continue  # 已经过期的看台账和到期清单，不塞日历
        for n in remind:
            rd = max(r["due"] - timedelta(days=n), today) if left <= n else r["due"] - timedelta(days=n)
            ev.append({
                "kind": f"保函到期-{n}天", "no": r.get("no") or "", "date": rd,
                "summary": f"保函到期提醒：{r.get('no') or '—'} {r['type']} {wan(r.get('amount'))}，还剩 {left} 天",
                "desc": (f"受益人 {r.get('benef') or '—'}｜到期 {fmt_d(r['due'])}｜金额 {wan(r.get('amount'))}"
                         + (f"｜关联合同 {r['contract']}" if r.get("contract") else "")
                         + "。提前联系银行和受益人，办退回或延期。"),
            })
    ev.sort(key=lambda x: (x["date"], x["no"]))
    out, seen = [], set()
    for e in ev:
        k = (e["no"], e["date"])   # 进了提醒窗口的那几档会挤到同一天，只留一条
        if k in seen:
            continue
        seen.add(k)
        out.append(e)
    return out


# ---------- Excel ----------

def write_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    grey = PatternFill("solid", fgColor="EDEDED")

    rs = res["rows"]
    today, max_ratio = res["today"], res["max_ratio"]
    w1, w2 = res["warn"]

    wb = Workbook()
    ws = wb.active
    ws.title = "保函明细"
    ws["A1"] = f"保函台账（基准日 {today.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"共 {len(rs)} 笔，金额合计 {wan(res['total_amt'])}；"
        f"未退回 {len(res['active'])} 笔、占用额度 {wan(res['active_amt'])}；"
        f"已退回 {len(res['released'])} 笔 {wan(res['released_amt'])}；"
        f"已撤销 {len(res['cancelled'])} 笔 {wan(res['cancelled_amt'])}",
        f"到期分档：已过期未退回 {res['stages'].get('已过期未退回', 0)} 笔、"
        f"{w1} 天内到期 {res['stages'].get(f'{w1} 天内到期', 0)} 笔、"
        f"{w2} 天内到期 {res['stages'].get(f'{w2} 天内到期', 0)} 笔、"
        f"正常 {res['stages'].get('正常', 0)} 笔",
        f"保函比例 = 保函金额 ÷ 合同金额，上限按 {max_ratio * 100:.0f}% 看（--max-ratio 可改）；"
        f"占用额度只算未退回、未撤销的",
    ]
    for t in meta:
        lines.append(t)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1

    head = ["序号", "编号", "类型", "受益人", "金额（元）", "开立日", "到期日", "剩余天数", "到期分档",
            "状态", "退回日", "占用额度（元）", "关联合同", "合同金额（元）", "保函比例", "开立银行",
            "备注", "标记"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 4)
    for j, w in enumerate([5, 14, 9, 18, 13, 11, 11, 8, 13, 8, 11, 13, 13, 13, 8, 12, 18, 24], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    order = {"已过期未退回": 0, f"{w1} 天内到期": 1, f"{w2} 天内到期": 2,
             "日期倒挂": 3, "到期日缺失": 4, "正常": 5, "已退回": 6, "已撤销": 7}
    for r, d in enumerate(sorted(rs, key=lambda x: (order.get(x["stage"], 9),
                                                    x.get("due") or date(2100, 1, 1))), hrow + 1):
        vals = [r - hrow, d.get("no"), d["type"], d.get("benef"), d.get("amount"), d.get("open"),
                d.get("due"), d["left"], d["stage"], d.get("status"), d.get("back"),
                d.get("amount") if d["occupied"] else None, d.get("contract"), d.get("camount"),
                d["ratio"], d.get("bank"), d.get("note"), "；".join(
                    f"{i['type']}" for i in res["issues"] if i["where"].startswith(f"第 {d['row']} 行"))]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (5, 12, 14):
                c.number_format = "#,##0"
            elif j in (6, 7, 11):
                c.number_format = "yyyy-mm-dd"
            elif j == 15:
                c.number_format = "0.0%"
            if j in (1, 2, 3, 8, 9, 10):
                c.alignment = Alignment(horizontal="center")
        if d["stage"] == "已过期未退回":
            for j in (7, 8, 9):
                ws.cell(r, j).fill = red
        elif d["stage"] == f"{w1} 天内到期":
            for j in (7, 8, 9):
                ws.cell(r, j).fill = yellow
        elif d["stage"] == f"{w2} 天内到期":
            for j in (9,):
                ws.cell(r, j).fill = green
        elif d["stage"] in ("已退回", "已撤销"):
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = grey
        if d["ratio"] is not None and d["occupied"] and d["ratio"] > max_ratio + 1e-9:
            ws.cell(r, 15).fill = yellow

    def table_sheet(title, head_, rows_, widths_, money_cols=(), pct_cols=(), center_cols=()):
        sh = wb.create_sheet(title)
        for j, h in enumerate(head_, 1):
            c = sh.cell(1, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        sh.freeze_panes = "B2"
        for j, w in enumerate(widths_, 1):
            sh.column_dimensions[get_column_letter(j)].width = w
        for r, vals in enumerate(rows_, 2):
            for j, v in enumerate(vals, 1):
                c = sh.cell(r, j, v)
                if j in money_cols:
                    c.number_format = "#,##0"
                elif j in pct_cols:
                    c.number_format = "0.0%"
                if j in center_cols:
                    c.alignment = Alignment(horizontal="center")
        return sh

    head_t = ["类型", "笔数", "金额合计（元）", "金额占比", "未退回笔数", "占用额度（元）", "占用占比"]
    rows_t = []
    for name, d in sorted(res["by_type"].items(), key=lambda x: -x[1]["aamt"]):
        rows_t.append([name, d["n"], d["amt"], (d["amt"] / res["total_amt"]) if res["total_amt"] else None,
                       d["an"], d["aamt"], (d["aamt"] / res["active_amt"]) if res["active_amt"] else None])
    table_sheet("按类型", head_t, rows_t, [12, 8, 15, 10, 11, 15, 10],
                money_cols=(3, 6), pct_cols=(4, 7), center_cols=(2, 5))

    head_b = ["受益人", "笔数", "金额合计（元）", "未退回笔数", "占用额度（元）", "最近到期日"]
    rows_b = []
    for name, d in sorted(res["by_benef"].items(), key=lambda x: -x[1]["aamt"]):
        rows_b.append([name, d["n"], d["amt"], d["an"], d["aamt"], d["next"]])
    sh = table_sheet("按受益人", head_b, rows_b, [20, 8, 15, 11, 15, 12],
                     money_cols=(3, 5), center_cols=(2, 4, 6))
    for r in range(2, 2 + len(rows_b)):
        sh.cell(r, 6).number_format = "yyyy-mm-dd"

    head_c = ["关联合同", "合同金额（元）", "保函数", "未退回笔数", "未退回金额（元）", "合计比例",
              "上限", "判定"]
    rows_c = []
    for name, d in sorted(res["by_contract"].items(), key=lambda x: -x[1]["aamt"]):
        rows_c.append([name, d["camount"], d["n"], d["an"], d["aamt"], d["ratio"], max_ratio,
                       "超上限" if d["over"] else ("没填合同金额" if d["ratio"] is None else "正常")])
    table_sheet("按合同额度", head_c, rows_c, [16, 15, 8, 11, 16, 10, 8, 8],
                money_cols=(2, 5), pct_cols=(6, 7), center_cols=(3, 4, 8))

    head_e = ["编号", "类型", "受益人", "金额（元）", "到期日", "剩余天数", "到期分档", "建议动作"]
    rows_e = []
    for r in sorted([x for x in rs if x["occupied"]],
                    key=lambda x: (x.get("due") or date(2100, 1, 1), x.get("no") or "")):
        if r["stage"] == "已过期未退回":
            act = f"已过期 {-r['left']} 天还没退回：马上找银行办退回或延期"
        elif r["stage"] == "已到期" or (r["left"] is not None and r["left"] < 0):
            act = "核对到期日和状态"
        elif r["left"] is not None and r["left"] <= w1:
            act = f"{r['left']} 天内到期：提前办退回或延期，别等到期当天"
        elif r["left"] is not None and r["left"] <= w2:
            act = "开始准备退回或延期材料"
        elif r["stage"] in ("日期倒挂", "到期日缺失"):
            act = "先改日期，再算到期"
        else:
            act = "到期前 30 天再跟"
        rows_e.append([r.get("no"), r["type"], r.get("benef"), r.get("amount"), r.get("due"),
                       r["left"], r["stage"], act])
    sh = table_sheet("到期清单", head_e, rows_e, [14, 9, 18, 13, 11, 8, 13, 44],
                     money_cols=(4,), center_cols=(2, 5, 6, 7))
    for r in range(2, 2 + len(rows_e)):
        sh.cell(r, 5).number_format = "yyyy-mm-dd"

    wb.save(str(out))


# ---------- 命令 ----------

def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-12-06 这样")
        return d
    return date.today()


def pick_sheet(sheets, sheet=None):
    names = {name for name, _ in sheets}
    if sheet and sheet not in names:
        raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(names)}")
    best = None
    for name, rows in sheets:
        if sheet and name != sheet:
            continue
        hrow, cols = find_header(rows)
        if hrow is None:
            continue
        if "amount" not in cols or "due" not in cols:
            continue
        sc = score(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def parse_warn(a):
    raw = getattr(a, "warn", None)
    if not raw:
        return WARN_DAYS
    nums = []
    for x in re.split(r"[,，/]+", str(raw)):
        x = x.strip()
        if not x:
            continue
        if not x.isdigit():
            raise hk.UserError("--warn 写成 30,60 这样（到期前多少天提醒）")
        nums.append(int(x))
    if len(nums) != 2 or nums[0] <= 0 or nums[1] <= nums[0]:
        raise hk.UserError("--warn 要两个递增的天数，比如 30,60")
    return tuple(nums)


def parse_remind(a):
    raw = getattr(a, "remind", None)
    if not raw:
        return REMIND_DAYS
    nums = []
    for x in re.split(r"[,，/]+", str(raw)):
        x = x.strip()
        if not x:
            continue
        if not x.isdigit() or int(x) <= 0:
            raise hk.UserError("--remind 写成 30,7 这样（日历提前几天的提醒）")
        nums.append(int(x))
    if not nums:
        raise hk.UserError("--remind 写成 30,7 这样")
    return tuple(sorted(set(nums), reverse=True))


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    best = pick_sheet(sheets, getattr(a, "sheet", None))
    if best is None:
        raise hk.UserError("没认出保函清单：表头至少要有「金额」和「到期日」两列，表头放在前几行，别合并单元格")
    _, sheet, rows, hrow, cols = best
    if "no" not in cols:
        raise hk.UserError("没认出「编号」列：表头写上 保函编号 / 编号")
    recs = parse_list(rows, hrow, cols)
    if not recs:
        raise hk.UserError("表头认出来了，但一笔保函也没读到：检查是不是从表头下面就开始空着")
    today = base_date(a)
    mr = getattr(a, "max_ratio", MAX_RATIO)
    if mr is None:
        mr = MAX_RATIO
    if mr > 1:
        mr = mr / 100.0
    res = analyze(recs, today, parse_warn(a), mr)
    res["source"] = f"{f.name} · {sheet}"
    res["cols"] = cols
    return f, res


def cmd_ledger(a):
    f, res = load(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "保函台账汇总.xlsx")
    ics = hk.new_path(out_dir / "保函到期提醒.ics")

    meta = [f"数据来源：{res['source']}；按 {res['today'].isoformat()} 算，表改过之后要重新跑。"]
    write_xlsx(xls, res, meta)
    events = build_events(res["rows"], res["today"], parse_remind(a))
    write_ics(ics, events)

    rs = res["rows"]
    issues = res["issues"]
    bad = [i for i in issues if i["lv"] == "✘"]
    warn = [i for i in issues if i["lv"] == "⚠"]
    w1, w2 = res["warn"]
    today = res["today"]

    print(f"读表：{res['source']}")
    print(f"{len(rs)} 笔保函；基准日 {today.isoformat()}；"
          f"到期分档 {w1} 天 / {w2} 天；保函比例上限 {res['max_ratio'] * 100:.0f}%")
    print("认出 " + str(len(res["cols"])) + " 列："
          + "、".join(NAME[r] for r in ORDER if r in res["cols"]))

    print(f"\n一、额度概况")
    print(f"  共 {len(rs)} 笔，金额合计 {wan(res['total_amt'])}")
    print(f"  未退回（在保）{len(res['active'])} 笔，占用额度 {wan(res['active_amt'])}")
    print(f"  已退回 {len(res['released'])} 笔 {wan(res['released_amt'])}；"
          f"已撤销 {len(res['cancelled'])} 笔 {wan(res['cancelled_amt'])}（这两类不占额度）")

    print(f"\n二、到期分档")
    for k in ("已过期未退回", f"{w1} 天内到期", f"{w2} 天内到期", "正常", "日期倒挂", "到期日缺失"):
        rows = [r for r in rs if r["stage"] == k]
        if rows or k in ("已过期未退回", f"{w1} 天内到期", f"{w2} 天内到期", "正常"):
            print(f"  {k}：{len(rows)} 笔 {wan(sum(r['amount'] or 0 for r in rows))}")

    print(f"\n三、按类型（全部 / 其中未退回占用）")
    trows = [[k, str(v["n"]), wan(v["amt"]), str(v["an"]), wan(v["aamt"])]
             for k, v in sorted(res["by_type"].items(), key=lambda x: -x[1]["aamt"])]
    print_table(["类型", "笔数", "金额合计", "未退回", "占用额度"], trows)

    print(f"\n四、按受益人（按占用额度排）")
    brows = [[k, str(v["n"]), wan(v["amt"]), str(v["an"]), wan(v["aamt"]),
              fmt_d(v["next"]) if v["next"] else "—"]
             for k, v in sorted(res["by_benef"].items(), key=lambda x: -x[1]["aamt"])[:8]]
    print_table(["受益人", "笔数", "金额合计", "未退回", "占用额度", "最近到期"], brows)

    if res["by_contract"]:
        print(f"\n五、按合同看保函比例（上限 {res['max_ratio'] * 100:.0f}%）")
        crows = [[k, wan(v["camount"]), str(v["n"]), wan(v["aamt"]), pct(v["ratio"]),
                  "超上限" if v["over"] else ("没填合同金额" if v["ratio"] is None else "正常")]
                 for k, v in sorted(res["by_contract"].items(), key=lambda x: -x[1]["aamt"])]
        print_table(["关联合同", "合同金额", "笔数", "未退回金额", "合计比例", "判定"], crows)

    print(f"\n六、最近要办的（未退回、按到期日排）")
    soon = sorted([r for r in rs if r["occupied"] and r["left"] is not None and r["left"] <= w2
                   and r["stage"] not in ("日期倒挂", "到期日缺失")],
                  key=lambda x: x["left"])
    if soon:
        for r in soon[:10]:
            tail = f"已过期 {-r['left']} 天未退回" if r["left"] < 0 else f"还剩 {r['left']} 天"
            print(f"  {r.get('no') or '—'} {r['type']}｜{r.get('benef') or '—'}｜{wan(r.get('amount'))}"
                  f"｜到期 {fmt_d(r.get('due'))}（{tail}）")
    else:
        print(f"  没有 {w2} 天内到期或已过期未退回的。")

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条" + ("（先跑 check 看怎么改）" if bad else ""))

    print("\n已生成：")
    print(f"  {xls}")
    print("    5 张表：保函明细（剩余天数、到期分档、占用额度、保函比例、标记）、"
          "按类型、按受益人、按合同额度、到期清单")
    print(f"  {ics}")
    print(f"    {len(events)} 条日历：到期前 " + "、".join(str(n) for n in parse_remind(a)) + " 天各一条")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    fails, lines = selftest()
    print("自检：内置小例子（不读文件，直接断言计算口径）")
    for lv, label, got in lines:
        print(f"  {lv} {label}　实际：{got}")
    print(f"  {len(lines) - len(fails)}/{len(lines)} 项通过")

    if getattr(a, "file", None):
        print()
        try:
            f, res = load(a)
        except hk.UserError as e:
            print(f"✘ {e}")
            return 2
        issues = res["issues"]
        order = {"✘": 0, "⚠": 1, "·": 2}
        print(f"数据检查：{res['source']}　{len(res['rows'])} 笔保函　基准日 {res['today'].isoformat()}")
        if not issues:
            print("  没有发现问题。")
        for i in sorted(issues, key=lambda x: order.get(x["lv"], 3)):
            print(f"  {i['lv']} {i['type']}｜{i['where']}　{i['desc']}")
            print(f"     怎么改：{i['fix']}")
        bad = sum(1 for i in issues if i["lv"] == "✘")
        warn = sum(1 for i in issues if i["lv"] == "⚠")
        print(f"  合计 ✘ {bad} 条、⚠ {warn} 条")
        if bad:
            print("  先把 ✘ 改掉再出表，不然剩余天数和占用额度都不可信。")

    print()
    print("结论：" + ("全部通过，计算口径没问题。" if not fails else f"{len(fails)} 项不对，先别用这个结果。"))
    return 2 if fails else 0


def selftest():
    """内置小例子，断言计算口径。返回 (fails, lines)。"""
    fails, lines = [], []

    def ok(cond, label, got):
        lines.append(("✔" if cond else "✘", label, got))
        if not cond:
            fails.append(label)

    TODAY = date(2026, 12, 6)

    def row(**kw):
        base = {"row": 2, "no": "B1", "type": "投标保函", "benef": "华东城建", "amount": 500000.0,
                "open": date(2025, 1, 10), "due": date(2026, 1, 10), "status": "在保", "back": None,
                "contract": "", "camount": None, "bank": "", "note": "",
                "due_raw": "", "amount_raw": 500000}
        base.update(kw)
        return base

    def run(rows_, warn=(30, 60), mr=0.30):
        return analyze(rows_, TODAY, warn, mr)

    # 手算场景：3 笔
    three = [
        row(no="投标", type="投标保函", amount=500000, open=date(2025, 1, 10), due=date(2026, 1, 10)),
        row(no="履约", type="履约保函", amount=1000000, open=date(2025, 6, 1), due=date(2026, 12, 31),
            contract="HT-2025-03", camount=5000000),
        row(no="质量", type="质量保函", amount=200000, open=date(2024, 3, 1), due=date(2025, 3, 1),
            status="已退回", back=date(2025, 3, 5), contract="HT-2025-03", camount=5000000),
    ]
    r = run(three)
    by = {x["no"]: x for x in r["rows"]}

    # 1. 未退回 2 笔，占用 50 + 100 = 150 万
    ok(len(r["active"]) == 2 and r["active_amt"] == 1500000,
       "3 笔里未退回 2 笔：占用 50 + 100 = 150 万", f"{len(r['active'])} 笔 / {wan(r['active_amt'])}")

    # 2. 投标保函到期 2026-01-10，已过期未退回
    ok(by["投标"]["left"] == -330 and by["投标"]["stage"] == "已过期未退回",
       "投标保函：到期 2026-01-10，剩余 −330 天，已过期未退回",
       f"{by['投标']['left']} 天 / {by['投标']['stage']}")

    # 3. 履约保函 2026-12-31，还剩 25 天，30 天内到期
    ok(by["履约"]["left"] == 25 and by["履约"]["stage"] == "30 天内到期",
       "履约保函：到期 2026-12-31，剩余 25 天，30 天内到期",
       f"{by['履约']['left']} 天 / {by['履约']['stage']}")

    # 4. 质量保函已退回，不占额度
    ok(by["质量"]["stage"] == "已退回" and not by["质量"]["occupied"],
       "质量保函已退回：不占额度", f"{by['质量']['stage']} / 占用 {wan(by['质量']['amount'] if by['质量']['occupied'] else 0)}")

    # 5. 按类型：投标 50、履约 100、质量 20（按全部）；占用 50 + 100
    t = r["by_type"]
    ok(abs(t["投标"]["amt"] - 500000) < 1e-9 and abs(t["履约"]["amt"] - 1000000) < 1e-9
       and abs(t["质量"]["amt"] - 200000) < 1e-9,
       "按类型金额（全部）：投标 50、履约 100、质量 20 万",
       f"{wan(t['投标']['amt'])} / {wan(t['履约']['amt'])} / {wan(t['质量']['amt'])}")
    ok(abs(t["投标"]["aamt"] + t["履约"]["aamt"] - 1500000) < 1e-9 and t["质量"]["aamt"] == 0,
       "按类型占用：投标 50 + 履约 100，质量已退回不算",
       f"{wan(t['投标']['aamt'])} + {wan(t['履约']['aamt'])}，质量 {wan(t['质量']['aamt'])}")

    # 6. 履约 100 万 ÷ 合同 500 万 = 20%，不超 30%
    ok(abs(by["履约"]["ratio"] - 0.20) < 1e-9
       and not any(i["type"] == "保函比例超上限" for i in r["issues"]),
       "履约 100 万 ÷ 合同 500 万 = 20%：不超上限", pct(by["履约"]["ratio"]))

    # 7. 合同金额改成 300 万 → 33.3%，超 30% 标 ⚠
    r2 = run([row(no="履约", type="履约保函", amount=1000000, open=date(2025, 6, 1),
                  due=date(2026, 12, 31), contract="HT-X", camount=3000000)])
    ok(any(i["type"] == "保函比例超上限" and i["lv"] == "⚠" for i in r2["issues"]),
       "履约 100 万 ÷ 合同 300 万 = 33.3%：超上限标 ⚠", pct(r2["rows"][0]["ratio"]))

    # 8. 到期日早于开立日 → ✘
    r3 = run([row(no="倒挂", open=date(2026, 6, 1), due=date(2026, 1, 1))])
    ok(r3["rows"][0]["stage"] == "日期倒挂"
       and any(i["type"] == "到期日早于开立日" and i["lv"] == "✘" for i in r3["issues"]),
       "到期日早于开立日：报 ✘「到期日早于开立日」", r3["rows"][0]["stage"])

    # 9. 30 / 60 天分档边界
    def stage_at(n):
        return run([row(due=TODAY + timedelta(days=n))])["rows"][0]["stage"]
    ok(stage_at(30) == "30 天内到期" and stage_at(31) == "60 天内到期"
       and stage_at(60) == "60 天内到期" and stage_at(61) == "正常",
       "分档边界：剩 30 天→30 天内、31/60 天→60 天内、61 天→正常",
       f"{stage_at(30)} / {stage_at(31)} / {stage_at(60)} / {stage_at(61)}")

    # 10. 已撤销不占额度
    r4 = run([row(no="撤", amount=2000000, status="已撤销", due=TODAY + timedelta(days=200))])
    ok(not r4["rows"][0]["occupied"] and r4["active_amt"] == 0,
       "已撤销：不计占用额度", f"{r4['rows'][0]['stage']} / {wan(r4['active_amt'])}")

    # 11. 到期日填不出 → ✘，不算额度
    r5 = run([row(no="缺", due=None)])
    ok(any(i["type"] == "到期日填不出" and i["lv"] == "✘" for i in r5["issues"])
       and r5["active_amt"] == 0,
       "到期日空着：报 ✘，这一笔不算额度", f"{wan(r5['active_amt'])}")

    # 12. 已退回但没填退回日 → ⚠
    r6 = run([row(no="退", status="已退回", back=None, due=TODAY - timedelta(days=10))])
    ok(any(i["type"] == "已退回没填退回日" and i["lv"] == "⚠" for i in r6["issues"]),
       "已退回但没填退回日：给 ⚠", "有 ⚠" if r6["issues"] else "没标")

    # 13. 编号重复 → ⚠，两笔都统计
    r7 = run([row(no="D1"), row(no="D1", due=TODAY + timedelta(days=90))])
    ok(any(i["type"] == "编号重复" and i["lv"] == "⚠" for i in r7["issues"])
       and len(r7["active"]) == 2,
       "编号重复：给 ⚠，两笔都算占用", f"{len(r7['active'])} 笔 / 有 ⚠")

    # 14. 百分比写法：--max-ratio 0.2 时 25% 超限
    r8 = run([row(amount=250000, camount=1000000, contract="HT-Y")], mr=0.20)
    ok(any(i["type"] == "保函比例超上限" for i in r8["issues"]),
       "上限调成 20%：25% 就算超", pct(r8["rows"][0]["ratio"]))

    return fails, lines


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = base_date(a)

    def d(n):
        return today + timedelta(days=int(n))

    # 编号, 类型, 受益人, 金额, 开立日, 到期日, 状态, 退回日, 关联合同, 合同金额, 银行, 备注
    rows = [
        ("BH-2025-001", "投标保函", "华东城建集团", 500000, d(-695), d(-330), "在保", None, "", None,
         "工商银行", "一年期，已过期还没退回"),
        ("BH-2025-007", "履约保函", "华东城建集团", 1000000, d(-553), d(25), "在保", None,
         "HT-2025-03", 5000000, "工商银行", "年底到期"),
        ("BH-2024-002", "质量保函", "华东城建集团", 200000, d(-1010), d(-645), "已退回", None,
         "HT-2025-03", 5000000, "建设银行", "退回日漏填"),
        ("BH-2026-011", "预付款保函", "恒信设备", 800000, d(-200), d(120), "在保", None,
         "HT-2026-07", 8000000, "招商银行", ""),
        ("BH-2026-014", "履约保函", "新元重工", 1200000, d(-150), d(50), "在保", None,
         "HT-2026-11", 3000000, "中国银行", "比例偏高"),
        ("BH-2026-016", "投标保函", "南方电子", 500000, d(-30), d(5), "在保", None, "", None,
         "工商银行", "下周开标"),
        ("BH-2026-018", "质量保函", "金泰精密", 150000, d(10), d(-5), "在保", None, "", None,
         "农业银行", "日期写反了"),
        ("BH-2026-019", "履约保函", "远达自动化", 2000000, d(-90), d(200), "已撤销", None,
         "HT-2026-15", 6000000, "建设银行", "中标取消"),
        ("BH-2026-021", "投标保函", "金泰精密", 300000, d(-60), d(45), "在保", None, "", None,
         "招商银行", ""),
        ("BH-2026-019", "履约保函", "远达自动化", 2000000, d(-90), d(200), "已撤销", None,
         "HT-2026-15", 6000000, "建设银行", "和上面重复"),
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "保函清单.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "保函清单.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "保函清单"
    ws["A1"] = "示例保函清单（编号、受益人、金额都是编的，只用来试 check / ledger）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["编号", "类型", "受益人", "金额（元）", "开立日", "到期日", "状态", "退回日",
            "关联合同", "合同金额（元）", "开立银行", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j in (5, 6, 8):
                c.number_format = "yyyy-mm-dd"
            elif j in (4, 10):
                c.number_format = "#,##0"
    for j, w in enumerate([14, 11, 18, 13, 11, 11, 8, 11, 13, 13, 12, 20], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    wb.save(str(out))

    print(f"已存：{out}（一张表：保函清单）")
    print(f"{len(rows)} 笔保函；前 3 笔正好是手算示例：投标 50 万（已过期未退回）、"
          "履约 100 万（还剩 25 天）、质量 20 万（已退回）。")
    print("故意留了 4 处问题，用来试 check 能不能找出来：")
    print("  1. BH-2026-018 到期日早于开立日（✘ 日期倒挂）")
    print("  2. BH-2026-014 履约 120 万 ÷ 合同 300 万 = 40%，超过 30% 上限（⚠）")
    print("  3. BH-2024-002 状态已退回，但退回日空着（⚠）")
    print("  4. BH-2026-019 出现了两次（编号重复，⚠）")
    print("\n接着跑：check 保函清单.xlsx　和　ledger 保函清单.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读保函清单、能写台账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("日历 .ics 是手写的，只用标准库，不需要额外装包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="gl.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("ledger", help="出保函台账 Excel 和到期提醒 .ics")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里读哪张表（默认自动认）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算（默认今天），试数据时用")
    c.add_argument("--warn", help="到期分档的天数，默认 30,60")
    c.add_argument("--remind", help="日历提前几天提醒，默认 30,7")
    c.add_argument("--max-ratio", type=float, default=MAX_RATIO,
                   help="保函金额 ÷ 合同金额 的上限，默认 0.30（写 30 也认）")
    c = s.add_parser("check", help="自检：内置小例子断言计算口径；给文件时顺便查数据")
    c.add_argument("file", nargs="?", help="要检查的保函清单（可不填）")
    c.add_argument("--sheet")
    c.add_argument("--today", help="按哪天算（默认今天）")
    c.add_argument("--warn", help="到期分档的天数，默认 30,60")
    c.add_argument("--max-ratio", type=float, default=MAX_RATIO)
    c = s.add_parser("sample", help="造一份示例保函清单（10 笔，故意留 4 处问题）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="按哪天造示例日期（默认今天）")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
