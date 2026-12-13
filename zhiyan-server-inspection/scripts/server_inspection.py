"""服务器巡检记录：读主机清单（主机名、IP、用途、负责人、环境、应巡检频率）和巡检记录
（日期、主机、巡检项、结果、指标值、阈值、巡检人），算每台主机的巡检覆盖率、实际巡检次数、
异常项次数、当前连续异常天数、指标超阈值，按主机和巡检项汇总异常率，生产环境异常单独加权；
查主机不在清单、期间内漏检、连续异常 ≥3 天、阈值缺失、IP 重复、结果为空。
出巡检汇总.xlsx、异常清单.xlsx、可用率统计.xlsx。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import math
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("巡检统计只按表里的记录算：应巡检次数按频率和统计期间推，覆盖率是账面覆盖率，"
            "不代表主机真的可用；指标超阈值只是按「越大越差」比数字，告警以监控系统为准。")

CONSEC_LIMIT = 3      # 连续异常几天算问题
PROD_WEIGHT = 3       # 生产环境异常的加权倍数
STD_ITEMS = ("CPU", "内存", "磁盘", "网络", "进程", "日志")

# ---------- 表头 ----------

HOST_ALIASES = {
    "host": ("主机名", "主机", "服务器名", "服务器", "设备名", "设备", "实例名", "节点", "hostname", "host"),
    "ip": ("ip地址", "ip", "ipv4", "内网ip", "主机ip", "地址", "管理ip"),
    "use": ("用途", "业务用途", "系统用途", "承载业务", "角色", "所属系统"),
    "owner": ("负责人", "责任人", "管理员", "运维负责人", "联系人", "保管人"),
    "env": ("环境", "所属环境", "部署环境", "运行环境", "网络环境", "环境类型"),
    "freq": ("应巡检频率", "巡检频率", "频率", "巡检周期", "应巡检周期", "频次", "周期", "频率要求"),
    "note": ("备注", "说明"),
}
HOST_ORDER = ["host", "ip", "use", "owner", "env", "freq", "note"]
HOST_NAME = {"host": "主机名", "ip": "IP", "use": "用途", "owner": "负责人",
             "env": "环境", "freq": "应巡检频率", "note": "备注"}

REC_ALIASES = {
    "date": ("日期", "巡检日期", "检查日期", "巡检时间", "时间", "记录日期"),
    "host": ("主机", "主机名", "服务器", "服务器名", "设备", "节点"),
    "item": ("巡检项", "巡检项目", "检查项", "检查项目", "指标项", "项目", "巡检内容"),
    "result": ("结果", "巡检结果", "检查结果", "状态", "是否正常", "结论", "判定"),
    "value": ("指标值", "实测值", "实际值", "读数", "当前值", "值", "测量值"),
    "threshold": ("阈值", "参考值", "标准值", "告警阈值", "门限", "临界值", "标准"),
    "who": ("巡检人", "检查人", "操作人", "执行人", "值班人", "巡检员"),
    "note": ("备注", "说明", "问题描述"),
}
REC_ORDER = ["date", "host", "item", "result", "value", "threshold", "who", "note"]
REC_NAME = {"date": "日期", "host": "主机", "item": "巡检项", "result": "结果",
            "value": "指标值", "threshold": "阈值", "who": "巡检人", "note": "备注"}

OK_WORDS = ("正常", "良好", "无异常", "正常范围", "通过", "符合", "ok", "pass", "normal",
            "healthy", "good", "y", "yes")
BAD_WORDS = ("异常", "不正常", "故障", "告警", "报警", "失败", "超标", "超限", "超阈值", "超出",
             "ng", "fail", "bad", "error", "warning", "critical", "warning", "宕机", "离线")
PROD_WORDS = ("生产", "正式", "线上", "prod", "production", "prd")
TEST_WORDS = ("测试", "试验", "预发", "uat", "test", "testing", "staging", "演练")

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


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


def score_hosts(cols):
    if "host" not in cols:
        return -1
    if "date" in cols or "result" in cols:
        return -1
    return (len(cols) + (3 if "freq" in cols else 0) + (2 if "ip" in cols else 0)
            + (1 if "env" in cols else 0))


def score_recs(cols):
    if "date" not in cols or "host" not in cols:
        return -1
    if "result" not in cols and "item" not in cols:
        return -1
    return (len(cols) + (3 if "result" in cols else 0) + (2 if "item" in cols else 0)
            + (2 if "value" in cols else 0))


def find_header(rows, aliases, order, scorer):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = scorer(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


# ---------- 读文件 ----------

def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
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
    m = DATE_RE.search(str(v).strip())
    if not m:
        return None
    try:
        if m.group("y4"):
            return date(int(m.group("y4")), int(m.group("m4")), int(m.group("d4")))
        return date(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")))
    except ValueError:
        return None


def to_num(v):
    """指标值和阈值转数字：认 92、92.5、92%、1,024、63 ms。转不了返回 None（不比较、不报错）。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return Decimal(v)
    if isinstance(v, float):
        return Decimal(str(v))
    s = str(v).strip()
    for ch in ("%", "％", ",", "，", " ", "　"):
        s = s.replace(ch, "")
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if not m:
        return None
    try:
        return Decimal(m.group(0))
    except InvalidOperation:
        return None


def fmt_d(d):
    return "" if d is None else d.isoformat()


def pct(x):
    return "—" if x is None else f"{x * 100:.1f}%"


def dnum(x):
    return "—" if x is None else (f"{x:,.0f}" if x == x.to_integral_value() else f"{x}")


# ---------- 解析 ----------

def parse_hosts(rows, hrow, cols):
    out = []
    for i, r in enumerate(rows[hrow + 1:], hrow + 2):
        def g(k):
            j = cols.get(k)
            return r[j] if j is not None and j < len(r) else None

        vals = {k: ("" if g(k) is None else str(g(k)).strip()) for k in HOST_ORDER}
        if not any(vals.values()):
            continue
        out.append({"row": i, "name": vals["host"], "ip": vals["ip"], "use": vals["use"],
                    "owner": vals["owner"], "env": vals["env"], "freq": vals["freq"],
                    "note": vals["note"]})
    return out


def parse_recs(rows, hrow, cols):
    out = []
    for i, r in enumerate(rows[hrow + 1:], hrow + 2):
        def g(k):
            j = cols.get(k)
            return r[j] if j is not None and j < len(r) else None

        raw = {k: g(k) for k in REC_ORDER}
        if not any(str(raw[k] or "").strip() for k in REC_ORDER):
            continue
        out.append({
            "row": i,
            "date": parse_date(raw["date"]),
            "date_raw": "" if raw["date"] is None else str(raw["date"]).strip(),
            "host": "" if raw["host"] is None else str(raw["host"]).strip(),
            "item": "" if raw["item"] is None else str(raw["item"]).strip(),
            "result_raw": "" if raw["result"] is None else str(raw["result"]).strip(),
            "result": result_of(raw["result"]),
            "value": to_num(raw["value"]),
            "threshold": to_num(raw["threshold"]),
            "who": "" if raw["who"] is None else str(raw["who"]).strip(),
            "note": "" if raw["note"] is None else str(raw["note"]).strip(),
        })
    return out


def result_of(v):
    s = norm(v)
    if not s:
        return "?"
    if s.startswith(("无", "未")) and "异常" in s:
        return "ok"
    if any(b in s for b in BAD_WORDS):
        return "bad"
    if any(o in s for o in OK_WORDS):
        return "ok"
    return "?"


def env_key(v):
    s = norm(v)
    if any(w in s for w in PROD_WORDS):
        return "prod"
    if any(w in s for w in TEST_WORDS):
        return "test"
    return "?"


def freq_key(v):
    s = norm(v)
    if any(w in s for w in ("每日", "每天", "日", "天", "daily", "d")):
        return "daily"
    if any(w in s for w in ("每周", "每星期", "周", "week")):
        return "weekly"
    return "?"


ENV_LABEL = {"prod": "生产", "test": "测试", "?": "未填"}


# ---------- 计算 ----------

def week_blocks(start, days):
    out, k = [], 0
    last = start + timedelta(days=days - 1)
    while k * 7 < days:
        a = start + timedelta(days=k * 7)
        b = min(a + timedelta(days=6), last)
        out.append((a, b))
        k += 1
    return out


def analyze(hosts, recs, start=None, end=None, limit=CONSEC_LIMIT):
    problems = []

    def prob(lv, pos, what, fix):
        problems.append({"lv": lv, "pos": pos, "what": what, "fix": fix})

    # ---- 主机清单本身的问题 ----
    hostmap, ipmap = {}, {}
    for h in hosts:
        key = norm(h["name"])
        if not key:
            prob("✘", f"主机清单第 {h['row']} 行", "主机名是空的", "补上主机名，不然巡检记录对不上")
            continue
        if key in hostmap:
            prob("⚠", f"主机清单第 {h['row']} 行",
                 f"主机「{h['name']}」和前面某行重名", "同一台主机只留一行，多余的删掉")
            continue
        hostmap[key] = h
        ip = norm(h["ip"]).replace("－", ".").replace("-", ".")
        if ip:
            if ip in ipmap:
                prob("✘", f"主机清单第 {h['row']} 行",
                     f"IP {h['ip']} 和第 {ipmap[ip]['row']} 行的「{ipmap[ip]['name']}」重复",
                     "一台主机一个 IP：查是不是复制粘贴带过来的，或者虚拟机克隆没改")
            else:
                ipmap[ip] = h
        h["env_key"] = env_key(h["env"])
        h["freq_key"] = freq_key(h["freq"])
        if h["freq_key"] == "?":
            prob("⚠", f"主机清单第 {h['row']} 行",
                 f"主机「{h['name']}」的应巡检频率「{h['freq'] or '空'}」认不出",
                 "写 每日 或 每周；认不出的主机没法算应巡检次数")

    # ---- 记录本身的问题 ----
    for r in recs:
        pos = f"巡检记录第 {r['row']} 行"
        if r["date"] is None:
            prob("⚠", pos, f"日期「{r['date_raw'] or '空'}」认不出", "写成 2026-11-30 这种格式")
        key = norm(r["host"])
        if not key:
            prob("✘", pos, "主机是空的", "补上巡检的主机名")
        elif key not in hostmap:
            prob("✘", pos, f"主机「{r['host']}」不在主机清单里",
                 "主机清单漏登记就去补一行；名字写错了就对一下清单里的写法")
        if not r["result_raw"]:
            prob("✘", pos, "结果是空的", "填 正常 或 异常，空的这一项没法统计")
        elif r["result"] == "?":
            prob("⚠", pos, f"结果「{r['result_raw']}」认不出", "只写 正常 或 异常")
        if r["value"] is not None and r["threshold"] is None:
            prob("⚠", pos, "填了指标值但没填阈值", "补上阈值，不然判断不了有没有超阈值")
        if not r["item"]:
            prob("⚠", pos, "巡检项是空的", "填 CPU / 内存 / 磁盘 / 网络 / 进程 / 日志")

    # ---- 统计期间 ----
    dated = [r["date"] for r in recs if r["date"]]
    if not dated:
        if recs:
            raise hk.UserError("巡检记录里一条能认出日期的都没有：先看「日期」列写成了什么")
        raise hk.UserError("巡检记录是空的：先跑 sample 看看表该怎么填")
    s = start or min(dated)
    e = end or max(dated)
    if s > e:
        raise hk.UserError(f"统计期间不对：开始 {s} 比结束 {e} 还晚")
    days = (e - s).days + 1
    all_days = [s + timedelta(days=k) for k in range(days)]
    blocks = week_blocks(s, days)

    in_period = [r for r in recs if r["date"] and s <= r["date"] <= e]
    outside = len([r for r in recs if r["date"] and not (s <= r["date"] <= e)])
    # ---- 逐主机 ----
    stat = {}
    for key, h in hostmap.items():
        stat[key] = {"h": h, "recs": [], "dates": set()}
    for r in in_period:
        key = norm(r["host"])
        if key in stat:
            stat[key]["recs"].append(r)
            stat[key]["dates"].add(r["date"])
    # 主机不在清单的记录：只在「数据问题」里列出，不进任何汇总（按主机、按巡检项、可用率的合计才对得上）
    known = [r for r in in_period if norm(r["host"]) in stat]

    rows = []
    for key, st in stat.items():
        h = st["h"]
        rr = st["recs"]
        n_rec = len(rr)
        n_abn = sum(1 for r in rr if r["result"] == "bad")
        n_ok = sum(1 for r in rr if r["result"] == "ok")
        n_exc = sum(1 for r in rr if (r["value"] is not None and r["threshold"] is not None
                                      and r["value"] > r["threshold"]))
        actual = len(st["dates"])
        fk = h["freq_key"]
        expect = days if fk == "daily" else (math.ceil(days / 7) if fk == "weekly" else None)
        cover = (actual / expect) if expect else None

        # 当前连续异常天数：从统计期末往前，每天只要有异常就 +1，遇到没有异常的一天就停
        streak, miss_days = 0, []
        d = e
        while d >= s:
            day_recs = [r for r in rr if r["date"] == d]
            if any(r["result"] == "bad" for r in day_recs):
                streak += 1
            else:
                break
            d -= timedelta(days=1)

        # 漏检
        missing = []
        if fk == "daily":
            missing = [d for d in all_days if d not in st["dates"]]
        elif fk == "weekly":
            for a, b in blocks:
                if not any(a <= d <= b for d in st["dates"]):
                    missing.append((a, b))
        if missing:
            if fk == "daily":
                txt = "、".join(fmt_d(x) for x in missing[:6])
                if len(missing) > 6:
                    txt += f" 等 {len(missing)} 天"
            else:
                txt = "、".join(f"{fmt_d(a)}～{fmt_d(b)}" for a, b in missing[:4])
                if len(missing) > 4:
                    txt += f" 等 {len(missing)} 周"
            lv = "✘" if h["env_key"] == "prod" else "⚠"
            prob(lv, f"主机「{h['name']}」", f"期间内漏检：{txt}",
                 f"应巡检 {expect} 次只有 {actual} 次；补齐巡检记录，或者补一句为什么没巡")

        if streak >= limit:
            lv = "✘" if h["env_key"] == "prod" else "⚠"
            prob(lv, f"主机「{h['name']}」", f"连续 {streak} 天巡检异常（阈值 {limit} 天）",
                 "异常一直没消掉：查是不是没处理，或者没复核就继续标记异常")

        rows.append({
            "name": h["name"], "ip": h["ip"], "env": ENV_LABEL[h["env_key"]],
            "env_key": h["env_key"], "use": h["use"], "owner": h["owner"],
            "freq": h["freq"], "freq_key": fk,
            "expect": expect, "actual": actual, "cover": cover,
            "n_rec": n_rec, "n_abn": n_abn, "n_ok": n_ok, "n_exc": n_exc,
            "abn_rate": (n_abn / n_rec) if n_rec else None,
            "streak": streak,
            "avail": (n_ok / n_rec) if n_rec else None,
            "weighted": n_abn * (PROD_WEIGHT if h["env_key"] == "prod" else 1),
        })

    rows.sort(key=lambda x: (x["env_key"] != "prod", -x["weighted"], x["cover"] if x["cover"] is not None else 9,
                             x["name"]))
    for i, x in enumerate(rows, 1):
        x["no"] = i

    # ---- 按巡检项 ----
    items = {}
    for r in known:
        it = r["item"] or "(未填)"
        z = items.setdefault(it, {"n": 0, "abn": 0, "exc": 0, "prod_abn": 0, "hosts": set()})
        z["n"] += 1
        z["hosts"].add(norm(r["host"]))
        if r["result"] == "bad":
            z["abn"] += 1
            h = hostmap.get(norm(r["host"]))
            if h is not None and h.get("env_key") == "prod":
                z["prod_abn"] += 1
        if r["value"] is not None and r["threshold"] is not None and r["value"] > r["threshold"]:
            z["exc"] += 1
    item_rows = []
    for it, z in items.items():
        item_rows.append({"item": it, "n": z["n"], "abn": z["abn"],
                          "rate": z["abn"] / z["n"] if z["n"] else None,
                          "exc": z["exc"], "prod_abn": z["prod_abn"],
                          "hosts": len(z["hosts"])})
    item_rows.sort(key=lambda x: (-(x["rate"] or 0), -x["abn"], x["item"]))

    # ---- 可用率（按日期 × 主机） ----
    avail = {}
    for r in known:
        key = (r["date"], norm(r["host"]))
        z = avail.setdefault(key, [0, 0])
        z[1] += 1
        if r["result"] == "ok":
            z[0] += 1
    day_rows = []
    for d in all_days:
        recs_d = [r for r in known if r["date"] == d]
        n_ok = sum(1 for r in recs_d if r["result"] == "ok")
        n_abn = sum(1 for r in recs_d if r["result"] == "bad")
        hosts_d = {norm(r["host"]) for r in recs_d}
        bad_hosts = sorted({r["host"] for r in recs_d if r["result"] == "bad"})
        day_rows.append({"date": d, "hosts": len(hosts_d), "n": len(recs_d),
                         "ok": n_ok, "abn": n_abn,
                         "rate": (n_ok / len(recs_d)) if recs_d else None,
                         "bad_hosts": "、".join(bad_hosts)})

    # ---- 异常记录 ----
    abn_rows = []
    for r in known:
        if r["result"] != "bad":
            continue
        h = hostmap.get(norm(r["host"]))
        exc = (r["value"] is not None and r["threshold"] is not None
               and r["value"] > r["threshold"])
        note = []
        if exc:
            note.append("超阈值")
        if r["value"] is not None and r["threshold"] is None:
            note.append("没填阈值，无法判断")
        if h is None:
            note.append("主机不在清单")
        elif h.get("env_key") == "prod":
            note.append("生产环境")
        abn_rows.append({"date": r["date"], "host": r["host"],
                         "env": ENV_LABEL[h["env_key"]] if h else "—",
                         "item": r["item"], "value": r["value"], "threshold": r["threshold"],
                         "exc": exc, "who": r["who"], "note": "；".join(note),
                         "row": r["row"]})

    abn_rows.sort(key=lambda x: (x["date"] is None, x["date"] or s, x["host"], x["item"]))

    # ---- 合计 ----
    t_expect = sum(x["expect"] or 0 for x in rows)
    t_actual = sum(x["actual"] for x in rows)
    total = {
        "hosts": len(rows), "expect": t_expect, "actual": t_actual,
        "cover": (t_actual / t_expect) if t_expect else None,
        "n_rec": sum(x["n_rec"] for x in rows), "n_abn": sum(x["n_abn"] for x in rows),
        "n_exc": sum(x["n_exc"] for x in rows),
        "abn_rate": (sum(x["n_abn"] for x in rows) / sum(x["n_rec"] for x in rows))
        if sum(x["n_rec"] for x in rows) else None,
        "prod_bad_hosts": [x["name"] for x in rows if x["env_key"] == "prod" and x["n_abn"] > 0],
        "prod_abn": sum(x["n_abn"] for x in rows if x["env_key"] == "prod"),
    }

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order.get(p["lv"], 9), p["pos"]))

    return {"hosts": rows, "items": item_rows, "avail": avail, "days": day_rows,
            "all_days": all_days, "abn": abn_rows, "problems": problems,
            "start": s, "end": e, "days_n": days, "total": total,
            "outside": outside, "limit": limit, "blocks": blocks}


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+%?", str(v)))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "head_fill": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center"),
        "bold": Font(bold=True),
        "big": Font(bold=True, size=12),
        "red_font": Font(color="9C0006"),
    }


def _sheet(wb, title, heading, note, head, rows, widths, numfmt=None, fills=None,
           first=False, total=None):
    from openpyxl.utils import get_column_letter
    st = _STYLE
    ws = wb.active if first else wb.create_sheet(title)
    if first:
        ws.title = title
    ws.append([heading])
    ws.cell(1, 1).font = st["big"]
    ws.append([note])
    ws.append(head)
    for j in range(1, len(head) + 1):
        c = ws.cell(3, j)
        c.font = st["bold"]
        c.fill = st["head_fill"]
        c.alignment = st["center"]
        c.border = st["box"]
    for i, vals in enumerate(rows):
        ws.append(list(vals))
        r = 4 + i
        for j in range(1, len(head) + 1):
            c = ws.cell(r, j)
            c.border = st["box"]
            if numfmt and j in numfmt:
                c.number_format = numfmt[j]
        if fills and fills[i]:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = st[fills[i]]
    if total is not None:
        ws.append(list(total))
        r = 4 + len(rows)
        for j in range(1, len(head) + 1):
            c = ws.cell(r, j)
            c.font = st["bold"]
            c.fill = st["green"]
            c.border = st["box"]
            if numfmt and j in numfmt:
                c.number_format = numfmt[j]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"
    return ws


_STYLE = None


def build_xlsx(paths, res, meta):
    global _STYLE
    from openpyxl import Workbook
    _STYLE = _styles()
    t = res["total"]

    # ---------- 巡检汇总 ----------
    wb = Workbook()
    head = ["序号", "主机名", "IP", "环境", "用途", "负责人", "频率", "应巡检",
            "实际巡检", "覆盖率", "巡检项数", "异常项数", "异常率", "超阈值项",
            "连续异常天", "可用率", "加权异常分", "提示"]
    rows, fills = [], []
    for x in res["hosts"]:
        tip = []
        if x["env_key"] == "prod" and x["n_abn"]:
            tip.append("生产环境异常，优先处理")
        if x["cover"] is not None and x["cover"] < 1:
            tip.append("有漏检")
        if x["streak"] >= res["limit"]:
            tip.append(f"连续异常 {x['streak']} 天")
        if x["n_exc"]:
            tip.append(f"{x['n_exc']} 项超阈值")
        fill = "red" if (x["env_key"] == "prod" and x["n_abn"]) else (
            "yellow" if x["streak"] >= res["limit"] else None)
        rows.append([x["no"], x["name"], x["ip"], x["env"], x["use"], x["owner"],
                     "每日" if x["freq_key"] == "daily" else ("每周" if x["freq_key"] == "weekly" else x["freq"]),
                     x["expect"], x["actual"], x["cover"], x["n_rec"], x["n_abn"],
                     x["abn_rate"], x["n_exc"], x["streak"], x["avail"], x["weighted"],
                     "；".join(tip)])
        fills.append(fill)
    total_row = ["合计", f"{t['hosts']} 台", "", "", "", "", "", t["expect"], t["actual"],
                 t["cover"], t["n_rec"], t["n_abn"], t["abn_rate"], t["n_exc"], "", "",
                 sum(x["weighted"] for x in res["hosts"]), ""]
    _sheet(wb, "按主机",
           f"服务器巡检汇总（{meta['start']}～{meta['end']}，共 {res['days_n']} 天）",
           f"数据来源：{meta['hosts_file']} + {meta['rec_file']}；覆盖率和可用率都是按表里的记录算的，"
           f"不代表主机真的在线。加权异常分 = 异常项数 ×（生产 {PROD_WEIGHT}、其他 1）。",
           head, rows, [5, 16, 14, 7, 14, 10, 7, 8, 8, 8, 9, 9, 8, 9, 10, 8, 10, 30],
           numfmt={10: "0.0%", 13: "0.0%", 16: "0.0%"},
           fills=fills, first=True, total=total_row)

    # 按巡检项
    head2 = ["巡检项", "巡检次数", "异常次数", "异常率", "超阈值次数", "生产异常次数", "涉及主机", "提示"]
    rows2 = []
    for x in res["items"]:
        tip = []
        if x["n"] and x["exc"] / x["n"] >= 0.1:
            tip.append("超阈值占比高，看看阈值定得合不合理")
        if x["rate"] is not None and x["rate"] >= 0.2:
            tip.append("异常率偏高，建议专项排查")
        rows2.append([x["item"], x["n"], x["abn"], x["rate"], x["exc"], x["prod_abn"],
                      x["hosts"], "；".join(tip)])
    n_tot = sum(x["n"] for x in res["items"])
    a_tot = sum(x["abn"] for x in res["items"])
    _sheet(wb, "按巡检项", "按巡检项汇总（哪一类指标最不稳）",
           "异常率 = 该巡检项异常次数 ÷ 该巡检项巡检次数；生产异常次数单独列出，生产上的问题优先看。",
           head2, rows2, [12, 10, 10, 9, 11, 13, 10, 36], numfmt={4: "0.0%"},
           total=["合计", n_tot, a_tot, (a_tot / n_tot) if n_tot else None,
                  sum(x["exc"] for x in res["items"]), sum(x["prod_abn"] for x in res["items"]),
                  len({x["item"] for x in res["items"]}), ""])
    wb.save(str(paths["sum"]))

    # ---------- 可用率统计 ----------
    wb2 = Workbook()
    hosts = [x["name"] for x in res["hosts"]]
    head3 = ["日期"] + hosts + ["当日合计"]
    rows3 = []
    for d in res["days"]:
        vals = []
        day_ok = day_n = 0
        for x in res["hosts"]:
            z = res["avail"].get((d["date"], norm(x["name"])))
            vals.append((z[0] / z[1]) if z else None)
            if z:
                day_ok += z[0]
                day_n += z[1]
        rows3.append([fmt_d(d["date"])] + vals + [(day_ok / day_n) if day_n else None])
    _sheet(wb2, "日期×主机", "可用率统计：当日无异常比例（按日期 × 主机）",
           "每个格子 = 那天这台主机巡检项里「正常」的比例；空白 = 那天没巡检记录（漏检或不到巡检日）。",
           head3, rows3, [12] + [13] * len(hosts) + [10],
           numfmt={j: "0.0%" for j in range(2, len(head3) + 1)}, first=True)

    head4 = ["主机名", "环境", "巡检天数", "应巡检", "实际巡检", "覆盖率", "有异常天数",
             "平均可用率", "最低可用率", "最低那天"]
    rows4 = []
    for x in res["hosts"]:
        ds = [(d["date"], res["avail"][(d["date"], norm(x["name"]))])
              for d in res["days"] if (d["date"], norm(x["name"])) in res["avail"]]
        rates = [(a, z[0] / z[1]) for a, z in ds]
        worst = min(rates, key=lambda p: p[1]) if rates else None
        rows4.append([x["name"], x["env"], len(ds), x["expect"], x["actual"], x["cover"],
                      sum(1 for _a, r in rates if r < 1),
                      (sum(r for _a, r in rates) / len(rates)) if rates else None,
                      worst[1] if worst else None, fmt_d(worst[0]) if worst else ""])
    _sheet(wb2, "按主机", "可用率统计（按主机）",
           "平均可用率 = 这台主机所有巡检日可用率的算术平均；最低那天用来找最差的一天。",
           head4, rows4, [16, 7, 9, 8, 9, 8, 10, 10, 10, 12],
           numfmt={6: "0.0%", 8: "0.0%", 9: "0.0%"})

    head5 = ["日期", "巡检主机数", "巡检项数", "正常项", "异常项", "当日可用率", "有异常的主机"]
    rows5 = []
    for d in res["days"]:
        rows5.append([fmt_d(d["date"]), d["hosts"], d["n"], d["ok"], d["abn"],
                      d["rate"], d["bad_hosts"]])
    _sheet(wb2, "按日期", "可用率统计（按日期）",
           "当日可用率 = 当天所有巡检项里「正常」的比例；连着几天低于 95% 说明整体在抖。",
           head5, rows5, [12, 10, 9, 8, 8, 10, 34], numfmt={6: "0.0%"},
           total=["合计", "", sum(d["n"] for d in res["days"]),
                  sum(d["ok"] for d in res["days"]), sum(d["abn"] for d in res["days"]),
                  t["n_rec"] and (t["n_rec"] - t["n_abn"]) / t["n_rec"], ""])
    wb2.save(str(paths["avail"]))

    # ---------- 异常清单 ----------
    wb3 = Workbook()
    head6 = ["序号", "日期", "主机名", "环境", "巡检项", "指标值", "阈值", "是否超阈值", "巡检人", "说明"]
    rows6 = []
    for i, a in enumerate(res["abn"], 1):
        rows6.append([i, fmt_d(a["date"]), a["host"], a["env"], a["item"],
                      a["value"], a["threshold"],
                      "超阈值" if a["exc"] else ("" if a["threshold"] is not None else "没填阈值"),
                      a["who"], a["note"]])
    _sheet(wb3, "异常记录", f"异常清单（共 {len(res['abn'])} 条异常记录）",
           "只列「结果 = 异常」的巡检记录；超阈值按「指标值 > 阈值」判，带不带 % 都按数字比。"
           "主机不在清单的记录不进汇总，只在「数据问题」里列行号。",
           head6, rows6, [5, 11, 16, 7, 10, 9, 9, 10, 11, 30], first=True)

    head7 = ["级别", "位置", "问题", "怎么改"]
    rows7 = []
    for p in res["problems"]:
        rows7.append([p["lv"], p["pos"], p["what"], p["fix"]])
    _sheet(wb3, "数据问题", f"数据问题（共 {len(res['problems'])} 条）",
           "✘ 必须改　⚠ 留意　· 看一眼。问题不影响明细的列出，但会影响覆盖率和异常率。",
           head7, rows7, [5, 26, 56, 44], fills=[{"✘": "red", "⚠": "yellow", "·": None}.get(p["lv"])
                                                 for p in res["problems"]])
    wb3.save(str(paths["bad"]))

    return paths


# ---------- 命令 ----------

def load_tables(a):
    f1 = hk.need_file(a.hosts, ".xlsx", ".xlsm", ".csv")
    sheets1 = open_book(f1, a.sheet_hosts)
    if a.records:
        f2 = hk.need_file(a.records, ".xlsx", ".xlsm", ".csv")
        sheets2 = open_book(f2, a.sheet_records)
        pool_h, pool_r = sheets1, sheets2
    else:
        f2 = f1
        pool_h = pool_r = sheets1

    def pick(pool, aliases, order, scorer, what):
        best = (-1, None, None, None)
        for name, rows in pool:
            hrow, cols, sc = find_header(rows, aliases, order, scorer)
            if sc > best[0]:
                best = (sc, name, rows, (hrow, cols))
        if best[0] < 0:
            raise hk.UserError(f"没找到{what}：检查表头，缺了关键列")
        sc, name, rows, (hrow, cols) = best
        if hrow is None:
            raise hk.UserError(f"「{name}」里找不到{what}表头：表头放在前几行，别合并单元格")
        return name, rows, hrow, cols

    hn, hrows, hh, hcols = pick(pool_h, HOST_ALIASES, HOST_ORDER, score_hosts, "主机清单")
    if a.records:
        rn, rrows, rh, rcols = pick(pool_r, REC_ALIASES, REC_ORDER, score_recs, "巡检记录")
    else:
        rest = [(n, r) for n, r in pool_r if n != hn]
        rn, rrows, rh, rcols = pick(rest or pool_r, REC_ALIASES, REC_ORDER, score_recs, "巡检记录")
    hosts = parse_hosts(hrows, hh, hcols)
    recs = parse_recs(rrows, rh, rcols)
    if not hosts:
        raise hk.UserError(f"「{hn}」里只有表头，没有主机；先跑 sample 看看表该怎么填")
    return {"hosts_file": f1.name, "rec_file": f2.name, "host_sheet": hn, "rec_sheet": rn,
            "hosts": hosts, "recs": recs, "hcols": hcols, "rcols": rcols}


def _run(a):
    data = load_tables(a)
    res = analyze(data["hosts"], data["recs"], parse_date(a.start), parse_date(a.end),
                  int(a.consec))
    return data, res


def print_head(data, res):
    print(f"读表：{data['hosts_file']}（表「{data['host_sheet']}」，{len(data['hosts'])} 台主机）"
          f" + {data['rec_file']}（表「{data['rec_sheet']}」，{len(data['recs'])} 条记录）")
    print("主机清单认出 " + str(len(data["hcols"])) + " 列："
          + "、".join(HOST_NAME[r] for r in HOST_ORDER if r in data["hcols"]))
    print("巡检记录认出 " + str(len(data["rcols"])) + " 列："
          + "、".join(REC_NAME[r] for r in REC_ORDER if r in data["rcols"]))
    print(f"统计期间：{fmt_d(res['start'])} ～ {fmt_d(res['end'])}（{res['days_n']} 天）"
          + (f"；期间外还有 {res['outside']} 条记录没算进来" if res["outside"] else ""))


def cmd_report(a):
    data, res = _run(a)
    print_head(data, res)
    t = res["total"]
    print(f"\n一、按主机（{t['hosts']} 台，覆盖 {pct(t['cover'])}，异常 {t['n_abn']} 项"
          f"，异常率 {pct(t['abn_rate'])}，超阈值 {t['n_exc']} 项）")
    rows = [[x["name"], x["env"], x["expect"], x["actual"], pct(x["cover"]),
             x["n_abn"], x["n_exc"], x["streak"], pct(x["avail"])] for x in res["hosts"]]
    print_table(["主机", "环境", "应巡检", "实际", "覆盖率", "异常", "超阈值", "连续", "可用率"], rows)

    print("\n二、按巡检项（异常率高的排前面）")
    rows = [[x["item"], x["n"], x["abn"], pct(x["rate"]), x["exc"], x["prod_abn"]]
            for x in res["items"]]
    print_table(["巡检项", "次数", "异常", "异常率", "超阈值", "生产异常"], rows)

    if t["prod_bad_hosts"]:
        print(f"\n三、生产环境异常（加权 {PROD_WEIGHT} 倍，优先处理）："
              f"{'、'.join(t['prod_bad_hosts'])} 共 {t['prod_abn']} 项")
    else:
        print("\n三、生产环境没有异常记录")

    n_bad = sum(1 for p in res["problems"] if p["lv"] == "✘")
    n_warn = sum(1 for p in res["problems"] if p["lv"] == "⚠")
    print(f"\n四、数据问题 {len(res['problems'])} 条（✘ {n_bad}、⚠ {n_warn}）")
    for p in res["problems"][:8]:
        print(f"  {p['lv']} {p['pos']}　{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见异常清单的「数据问题」表）")
    if not res["problems"]:
        print("  没发现问题。")

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    paths = {"sum": hk.new_path(out_dir / "巡检汇总.xlsx"),
             "bad": hk.new_path(out_dir / "异常清单.xlsx"),
             "avail": hk.new_path(out_dir / "可用率统计.xlsx")}
    meta = {"start": fmt_d(res["start"]), "end": fmt_d(res["end"]),
            "hosts_file": data["hosts_file"], "rec_file": data["rec_file"]}
    build_xlsx(paths, res, meta)
    print("\n已生成：")
    print(f"  {paths['sum']}　（按主机、按巡检项）")
    print(f"  {paths['bad']}　（异常记录、数据问题）")
    print(f"  {paths['avail']}　（日期×主机、按主机、按日期）")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    if not a.hosts:
        if (Path.cwd() / "主机清单.xlsx").is_file() and (Path.cwd() / "巡检记录.xlsx").is_file():
            a.hosts, a.records = "主机清单.xlsx", "巡检记录.xlsx"
        else:
            raise hk.UserError("check 要两个文件：check 主机清单.xlsx 巡检记录.xlsx；"
                               "没有的话先跑 sample 造一份")
    data, res = _run(a)
    print_head(data, res)
    n_bad = sum(1 for p in res["problems"] if p["lv"] == "✘")
    n_warn = sum(1 for p in res["problems"] if p["lv"] == "⚠")
    print(f"\n数据检查：{len(res['problems'])} 条问题（✘ {n_bad}、⚠ {n_warn}）")
    for p in res["problems"]:
        print(f"  {p['lv']} {p['pos']}　{p['what']}")
        print(f"      怎么改：{p['fix']}")
    if not res["problems"]:
        print("  没发现问题：主机、日期、结果、阈值都对得上。")
    t = res["total"]
    print(f"\n顺手核一下：{t['hosts']} 台主机，应巡检 {t['expect']} 次、实际 {t['actual']} 次"
          f"（{pct(t['cover'])}），异常 {t['n_abn']} 项，超阈值 {t['n_exc']} 项。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    end = parse_date(a.end) or date.today()
    start = end - timedelta(days=6)

    def d(k):
        return start + timedelta(days=k)

    out_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    if out_dir.suffix.lower() == ".xlsx":
        out_dir = out_dir.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    fh = hk.new_path(out_dir / "主机清单.xlsx")
    fr = hk.new_path(out_dir / "巡检记录.xlsx")

    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "主机清单"
    ws["A1"] = "主机清单（示例，主机名、IP 都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    hhead = ["主机名", "IP", "用途", "负责人", "环境", "应巡检频率", "备注"]
    for j, h in enumerate(hhead, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = st["head_fill"]
        c.alignment = Alignment(horizontal="center")
    hosts = [
        ("web-prod-01", "10.20.1.11", "门户网站", "张伟", "生产", "每日", ""),
        ("db-prod-01", "10.20.1.21", "主数据库", "李静", "生产", "每日", ""),
        ("app-test-01", "10.20.2.11", "应用测试机", "王强", "测试", "每日", ""),
        ("gw-prod-01", "10.20.1.41", "出口网关", "刘洋", "生产", "每日", ""),
        ("file-prod-01", "10.20.1.31", "文件服务器", "赵敏", "生产", "每周", ""),
        ("cache-test-01", "10.20.2.21", "缓存测试机", "陈晨", "测试", "每周", ""),
        ("bak-prod-01", "10.20.1.31", "备份机", "赵敏", "生产", "每周", "IP 和 file-prod-01 重复，故意留的"),
    ]
    for i, r in enumerate(hosts, 4):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([16, 14, 16, 10, 8, 12, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "巡检记录"
    ws2["A1"] = "巡检记录（结果写 正常 / 异常；指标值、阈值带不带 % 都认）"
    ws2["A1"].font = Font(bold=True, size=12)
    rhead = ["日期", "主机", "巡检项", "结果", "指标值", "阈值", "巡检人", "备注"]
    for j, h in enumerate(rhead, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = st["head_fill"]
        c.alignment = Alignment(horizontal="center")

    ITEMS = [("CPU", 35, 85, "%", "使用率"), ("内存", 60, 85, "%", "使用率"),
             ("磁盘", 70, 85, "%", "根分区使用率"), ("网络", 60, 200, "ms", "平均时延"),
             ("进程", 120, 150, "个", "进程数"), ("日志", 3, 50, "条", "错误条数")]

    # 每台主机的巡检日（相对 start 的序号）和人为埋的异常
    plan = {
        "web-prod-01": {"days": [0, 1, 2, 3, 4, 5, 6], "owner": "张伟",
                        "bad": {(4, 0): ("92%", "85%"), (5, 1): ("88%", "85%"),
                                (6, 2): ("90%", "85%")}},
        "db-prod-01": {"days": [0, 1, 2, 5, 6], "owner": "李静",
                       "bad": {(2, 4): ("168", "150")}},
        "app-test-01": {"days": [0, 1, 2, 3, 4, 5, 6], "owner": "王强",
                        "bad": {(1, 3): ("210", "200")}},
        "gw-prod-01": {"days": [1, 2, 3, 4, 5, 6], "owner": "刘洋",
                       "bad": {(5, 2): ("91%", "85%"), (6, 2): ("88%", "85%")},
                       "no_thr": {(2, 5), (3, 5)}},
        "file-prod-01": {"days": [1], "owner": "赵敏", "bad": {}},
        "cache-test-01": {"days": [], "owner": "陈晨", "bad": {}},
        "bak-prod-01": {"days": [], "owner": "赵敏", "bad": {}},
    }
    rows = []
    for hi, (name, plan_h) in enumerate(plan.items()):
        for di in plan_h["days"]:
            for ii, (item, base, thr, unit, _label) in enumerate(ITEMS):
                val = base + ((hi * 5 + di * 3 + ii * 7) % 11)
                thr_s = f"{thr}{'%' if unit == '%' else ''}"
                val_s = f"{val}%"
                result = "正常"
                if (di, ii) in plan_h["bad"]:
                    val_s, thr_s = plan_h["bad"][(di, ii)]
                    result = "异常"
                else:
                    val_s = f"{val}%" if unit == "%" else f"{val}"
                if (di, ii) in plan_h.get("no_thr", set()):
                    thr_s = ""
                note = ""
                if name == "file-prod-01" and item == "网络":
                    result = ""
                    note = "结果没填，故意留的"
                rows.append([d(di), name, item, result, val_s, thr_s,
                             plan_h["owner"], note])
    # 主机不在清单的巡检记录
    rows.append([d(3), "old-app-01", "CPU", "异常", "89%", "85%", "王强",
                 "这台主机早就下线了，故意留的"])
    rows.sort(key=lambda r: (r[0], r[1], r[2]))
    for i, r in enumerate(rows, 4):
        for j, v in enumerate(r, 1):
            c = ws2.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([12, 16, 10, 8, 10, 10, 10, 30], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(fh))
    wb2.save(str(fr))

    days = [(end - timedelta(days=6 - k)) for k in range(7)]
    print(f"已存：{fh}（7 台主机）、{fr}（{len(rows)} 条巡检记录）")
    print(f"巡检记录覆盖 {days[0]} ～ {days[-1]} 共 7 天，每天每台 6 个巡检项。")
    print("埋进去的情况：")
    print("  · web-prod-01 最后 3 天连续异常（CPU 92%、内存 88%、磁盘 90% 都超阈值）")
    print("  · db-prod-01 缺 2 天记录 → 应巡检 7 次、实际 5 次、覆盖率 71.4%")
    print("  · gw-prod-01 缺 1 天、最后 2 天磁盘超阈值、有 2 条日志没填阈值")
    print("  · app-test-01 网络时延 210 ms 超过阈值 200")
    print("  · cache-test-01、bak-prod-01 整期没巡检（每周一次，应 1 次实际 0 次）")
    print("  · file-prod-01 有一条网络巡检结果没填")
    print("  · old-app-01 不在主机清单里；bak-prod-01 的 IP 和 file-prod-01 重复")
    print("\n接着跑：report 主机清单.xlsx 巡检记录.xlsx　和　check 主机清单.xlsx 巡检记录.xlsx")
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
    p = argparse.ArgumentParser(prog="server_inspection.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("report", help="出巡检汇总、异常清单、可用率统计三个 Excel")
    c.add_argument("hosts", help="主机清单（xlsx/csv）")
    c.add_argument("records", nargs="?", help="巡检记录（xlsx/csv）；两张表在同一个文件里时可以省掉")
    c.add_argument("--start", help="统计开始日期（默认取巡检记录里最早的一天）")
    c.add_argument("--end", help="统计结束日期（默认取巡检记录里最晚的一天）")
    c.add_argument("--consec", type=int, default=CONSEC_LIMIT,
                   help=f"连续异常几天算问题，默认 {CONSEC_LIMIT}")
    c.add_argument("--sheet-hosts", help="主机清单在第几张工作表")
    c.add_argument("--sheet-records", help="巡检记录在第几张工作表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="数据检查：主机不在清单、漏检、连续异常、阈值缺失、IP 重复、结果为空")
    c.add_argument("hosts", nargs="?", help="主机清单（不给就在当前目录找 sample 生成的文件）")
    c.add_argument("records", nargs="?", help="巡检记录")
    c.add_argument("--start", help="统计开始日期")
    c.add_argument("--end", help="统计结束日期")
    c.add_argument("--consec", type=int, default=CONSEC_LIMIT, help="连续异常几天算问题")
    c.add_argument("--sheet-hosts", help="主机清单在第几张工作表")
    c.add_argument("--sheet-records", help="巡检记录在第几张工作表")

    c = s.add_parser("sample", help="造示例：主机清单 + 7 天巡检记录（埋了漏检、连续异常、超阈值、未知主机）")
    c.add_argument("--out", help="存到哪个文件或哪个目录")
    c.add_argument("--end", help="示例数据最后一天（默认今天）")

    a = p.parse_args(argv)
    return hk.run(p, {"report": cmd_report, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
