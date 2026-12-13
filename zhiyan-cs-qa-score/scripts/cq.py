"""客服会话质检：读会话明细（会话号、坐席、客户、发送时间、角色、内容）或一会话一行的汇总表
（会话号、坐席、开始时间、首次回复时间、结束时间、客户消息数、坐席消息数、评价），算首次响应、
平均响应、最长客户等待、会话时长、超时未回、禁语命中、未答问题、结束语缺失，按项扣分打 100 分制
质量分，出质检明细、坐席评分表和问题清单。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import statistics
import sys
import unicodedata
from datetime import date, datetime, time, timedelta
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("质检分只按会话记录里能算的东西算：坐席说得好不好、客户是不是真解决了，要人工抽听录音再判断；"
            "禁语命中是关键词匹配，可能是误判，进问题清单的都要人工复核。")

TIMEOUT = 300          # 客户等多久算超时未回（秒）
PASS_LINE = 80         # 合格线
FIRST_WARN = 60        # 首次响应超过 60 秒开始扣分
FIRST_BAD = 300        # 超过 300 秒按重的扣

DEFAULT_WEIGHTS = {"first60": 5, "first300": 10, "banned": 10,
                   "timeout": 5, "unanswered": 3, "closing": 2}
WEIGHT_NAME = {"first60": "首次响应超 60 秒", "first300": "首次响应超 300 秒", "banned": "每条禁语",
               "timeout": "超时未回每处", "unanswered": "未答问题每处", "closing": "无结束语"}

# ---------- 表头 ----------

DETAIL_ALIASES = {
    "sid": ("会话号", "会话编号", "会话id", "对话编号", "聊天编号", "sessionid", "咨询编号", "工单号"),
    "agent": ("坐席", "客服", "客服姓名", "坐席姓名", "客服代表", "服务人员", "处理人", "agent",
              "接待人", "客服专员"),
    "cust": ("客户", "客户名称", "用户", "买家", "访客", "客户昵称", "user", "customer"),
    "time": ("发送时间", "时间", "消息时间", "发送日期", "对话时间", "时间戳", "发生时间"),
    "role": ("角色", "发送方", "消息角色", "说话人", "消息类型", "类型"),
    "text": ("内容", "消息内容", "聊天内容", "文本", "消息", "对话内容", "话术"),
}
DETAIL_ORDER = ["sid", "agent", "cust", "time", "role", "text"]

SUMMARY_ALIASES = {
    "sid": ("会话号", "会话编号", "会话id", "对话编号", "聊天编号", "sessionid", "咨询编号", "工单号"),
    "agent": ("坐席", "客服", "客服姓名", "坐席姓名", "客服代表", "服务人员", "处理人", "agent",
              "接待人", "客服专员"),
    "start": ("开始时间", "会话开始时间", "首次咨询时间", "开始", "接入时间", "进入时间"),
    "first": ("首次回复时间", "首次响应时间", "第一次回复时间", "首响时间", "首次响应"),
    "end": ("结束时间", "会话结束时间", "最后消息时间", "结束", "离开时间"),
    "cust_n": ("客户消息数", "客户消息条数", "客户发言数", "客户消息数量"),
    "agent_n": ("坐席消息数", "客服消息数", "坐席发言数", "客服消息条数"),
    "rating": ("评价", "满意度", "评分", "客户评价", "评价结果", "服务评价"),
}
SUMMARY_ORDER = ["sid", "agent", "start", "first", "end", "cust_n", "agent_n", "rating"]

DETAIL_NAME = {"sid": "会话号", "agent": "坐席", "cust": "客户", "time": "发送时间",
               "role": "角色", "text": "内容"}
SUMMARY_NAME = {"sid": "会话号", "agent": "坐席", "start": "开始时间", "first": "首次回复时间",
                "end": "结束时间", "cust_n": "客户消息数", "agent_n": "坐席消息数", "rating": "评价"}

AGENT_ROLES = ("坐席", "客服", "客服代表", "客服专员", "人工", "人工客服", "服务人员", "专员",
               "agent", "rep", "staff", "卖家", "商家", "商家客服", "接待")
CUSTOMER_ROLES = ("客户", "用户", "买家", "访客", "消费者", "customer", "user", "guest", "买方")
SYSTEM_ROLES = ("系统", "系统消息", "系统提示", "机器人", "bot", "自动回复", "智能客服", "system", "sys")

CLOSING = ("感谢您的咨询", "感谢咨询", "感谢您的来电", "感谢来电", "还有什么可以帮", "还有什么能帮",
           "祝您", "再见", "不客气", "有问题随时", "随时联系", "随时联系我们", "请对本次服务",
           "麻烦您评价", "期待再次为您服务")

BANNED = [
    ("辱骂", ["滚出去", "闭嘴", "神经病", "你是不是傻", "笨死了"]),
    ("推诿", ["不关我事", "不是我负责", "不归我管", "你自己看", "找别人去", "我也没办法"]),
    ("绝对承诺", ["百分百", "100%", "保证解决", "绝对没问题", "肯定能退", "包退包换"]),
    ("索要敏感信息", ["提供验证码", "发一下验证码", "告诉我密码", "提供密码", "银行卡密码", "身份证号发我"]),
    ("威胁", ["投诉也没用", "随便你投诉", "你爱怎样怎样", "后果自负"]),
    ("泄露他人信息", ["其他客户的信息", "别的客户的电话", "其他客户的手机号"]),
    ("不专业", ["你自己不会看", "看不懂吗", "说了多少遍"]),
]

DT_RE = re.compile(
    r"(?P<y>\d{4})\s*[-/.年]\s*(?P<mo>\d{1,2})\s*[-/.月]\s*(?P<d>\d{1,2})\s*日?"
    r"(?:[\sT]+(?P<H>\d{1,2})\s*[:：时]\s*(?P<M>\d{1,2})(?:\s*[:：分]\s*(?P<S>\d{1,2}))?)?"
)
TIME_ONLY = re.compile(r"^\s*(?P<H>\d{1,2})\s*[:：]\s*(?P<M>\d{1,2})(?:\s*[:：]\s*(?P<S>\d{1,2}))?\s*$")
EXCEL_EPOCH = datetime(1899, 12, 30)


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def clean_text(v):
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()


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


def score_detail(cols):
    if not {"sid", "time", "role", "text"} <= set(cols):
        return 0
    return len(cols) * 2 + (3 if "agent" in cols else 0) + (2 if "cust" in cols else 0)


def score_summary(cols):
    if "sid" not in cols:
        return 0
    if "first" not in cols and not ("start" in cols and "end" in cols):
        return 0
    return len(cols) * 2 + (3 if "first" in cols else 0) + (2 if "end" in cols else 0)


def find_header(rows, kind):
    aliases, order = (DETAIL_ALIASES, DETAIL_ORDER) if kind == "detail" else (SUMMARY_ALIASES, SUMMARY_ORDER)
    best = (-1, None, {})
    for i, r in enumerate(rows[:20]):
        cols = detect_columns(r, aliases, order)
        sc = score_detail(cols) if kind == "detail" else score_summary(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet")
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


# ---------- 时间、数字 ----------

def parse_dt(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v
    if isinstance(v, date):
        return datetime.combine(v, time())
    if isinstance(v, time):
        return datetime.combine(date(1900, 1, 1), v)
    if isinstance(v, (int, float)):
        x = float(v)
        if 20000 <= x <= 80000:
            return EXCEL_EPOCH + timedelta(days=x)
        return None
    s = str(v).strip()
    m = TIME_ONLY.match(s)
    if m:
        try:
            return datetime(1900, 1, 1, int(m.group("H")), int(m.group("M")), int(m.group("S") or 0))
        except ValueError:
            return None
    m = DT_RE.search(s)
    if not m:
        return None
    try:
        H = int(m.group("H") or 0)
        M = int(m.group("M") or 0)
        S = int(m.group("S") or 0)
        return datetime(int(m.group("y")), int(m.group("mo")), int(m.group("d")), H, M, S)
    except ValueError:
        return None


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "")
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)", s)
    return float(m.group(1)) if m else None


def fmt_dt(d):
    return "" if d is None else d.strftime("%Y-%m-%d %H:%M:%S")


def secs(a, b):
    if a is None or b is None:
        return None
    return (b - a).total_seconds()


def role_kind(raw):
    t = norm(raw)
    if not t:
        return ""
    for k, group in (("system", SYSTEM_ROLES), ("agent", AGENT_ROLES), ("customer", CUSTOMER_ROLES)):
        if t in group:
            return k
    for k, group in (("system", SYSTEM_ROLES), ("agent", AGENT_ROLES), ("customer", CUSTOMER_ROLES)):
        if any(g in t for g in group if len(g) >= 2):
            return k
    return "?"


RATING_MAP = {"好评": "好评", "满意": "好评", "非常满意": "好评", "五分": "好评", "5": "好评",
              "中评": "中评", "一般": "中评", "三分": "中评", "3": "中评",
              "差评": "差评", "不满意": "差评", "非常不满意": "差评", "一分": "差评", "1": "差评", "2": "差评",
              "4": "好评"}


def rating_kind(raw):
    t = norm(raw)
    if not t:
        return ""
    return RATING_MAP.get(t, "?")


# ---------- 解析 ----------

def parse_detail(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        nz = [str(v).strip() for v in row if str(v if v is not None else "").strip()]
        if not nz:
            continue
        rec = {"row": i + 1, "bad": []}
        rec["sid"] = clean_text(g("sid"))
        rec["agent"] = clean_text(g("agent"))
        rec["cust"] = clean_text(g("cust"))
        rec["time_raw"] = clean_text(g("time"))
        rec["time"] = parse_dt(g("time"))
        if rec["time_raw"] and rec["time"] is None:
            rec["bad"].append(("time", rec["time_raw"]))
        rec["role_raw"] = clean_text(g("role"))
        rec["role"] = role_kind(rec["role_raw"])
        rec["text"] = clean_text(g("text"))
        out.append(rec)
    return out


def parse_summary(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        nz = [str(v).strip() for v in row if str(v if v is not None else "").strip()]
        if not nz:
            continue
        rec = {"row": i + 1, "bad": []}
        rec["sid"] = clean_text(g("sid"))
        rec["agent"] = clean_text(g("agent"))
        for key, label in (("start", "开始时间"), ("first", "首次回复时间"), ("end", "结束时间")):
            raw = g(key)
            rec["time_raw_" + key] = clean_text(raw)
            rec[key] = parse_dt(raw)
            if rec["time_raw_" + key] and rec[key] is None:
                rec["bad"].append((key, rec["time_raw_" + key]))
        rec["cust_n"] = to_num(g("cust_n"))
        rec["agent_n"] = to_num(g("agent_n"))
        rec["rating_raw"] = clean_text(g("rating"))
        rec["rating"] = rating_kind(rec["rating_raw"])
        out.append(rec)
    return out


# ---------- 计算 ----------

def banned_hits(text, extra):
    low = re.sub(r"\s+", "", str(text or "").lower())
    hits = []
    for kind, words in list(BANNED) + list(extra):
        for w in words:
            if w and w.lower() in low:
                hits.append((kind, w))
    return hits


def has_closing(text):
    t = re.sub(r"\s+", "", str(text or ""))
    return any(k in t for k in CLOSING)


def is_question(text):
    t = str(text or "").rstrip()
    return t.endswith("?") or t.endswith("？")


def analyze_session(sid, msgs, extra_banned, timeout, weights):
    live = [m for m in msgs if m["text"] and m["role"] in ("agent", "customer", "system")]
    timed = [m for m in live if m["time"] is not None]
    timed.sort(key=lambda m: (m["time"], m["row"]))
    cust = [m for m in timed if m["role"] == "customer"]
    agent = [m for m in timed if m["role"] == "agent"]
    agent_all = [m for m in live if m["role"] == "agent"]

    start = timed[0]["time"] if timed else None
    end = timed[-1]["time"] if timed else None
    duration = secs(start, end)

    first = None
    if cust and agent:
        first = max(secs(cust[0]["time"], agent[0]["time"]) or 0, 0)
    elif cust and not agent_all:
        first = None   # 坐席一句话没说

    waits = []
    for m in cust:
        nxt = next((a for a in agent if a["time"] > m["time"]), None)
        if nxt is not None:
            waits.append((nxt["time"] - m["time"]).total_seconds())
    avg_resp = sum(waits) / len(waits) if waits else None
    max_wait = max(waits) if waits else None
    # 超时未回只看第一次回复之后的中途等待：开头那次慢已经按「首次响应」扣过了，不重复扣
    timeouts = []
    for m in cust[1:]:
        nxt = next((a for a in agent if a["time"] > m["time"]), None)
        if nxt is not None and (nxt["time"] - m["time"]).total_seconds() > timeout:
            timeouts.append(m)

    unanswered = []
    for idx, m in enumerate(timed):
        if m["role"] != "customer" or not is_question(m["text"]):
            continue
        after = [a for a in agent if (a["time"], a["row"]) > (m["time"], m["row"])]
        if not after:
            unanswered.append(m)

    hits = []
    for m in agent_all:
        for kind, word in banned_hits(m["text"], extra_banned):
            hits.append((m, kind, word))

    closing_missing = False
    if agent:
        last_agent = agent[-1]
    elif agent_all:
        last_agent = agent_all[-1]
    else:
        last_agent = None
    if last_agent is not None and not has_closing(last_agent["text"]):
        closing_missing = True

    deduct = []
    if first is None and cust and not agent_all:
        d = weights["first300"]
        deduct.append(("首次响应", d, "坐席一句话没回"))
    elif first is not None and first > FIRST_BAD:
        d = weights["first300"]
        deduct.append(("首次响应", d, f"{first:.0f} 秒才回，超过 {FIRST_BAD} 秒"))
    elif first is not None and first > FIRST_WARN:
        d = weights["first60"]
        deduct.append(("首次响应", d, f"{first:.0f} 秒才回，超过 {FIRST_WARN} 秒"))
    if hits:
        deduct.append(("禁语", weights["banned"] * len(hits),
                       "、".join(f"{k}「{w}」" for _, k, w in hits)))
    if timeouts:
        deduct.append(("超时未回", weights["timeout"] * len(timeouts),
                       f"{len(timeouts)} 处客户等待超过 {timeout} 秒"))
    if unanswered:
        deduct.append(("未答问题", weights["unanswered"] * len(unanswered),
                       f"{len(unanswered)} 个问句坐席没回"))
    if closing_missing:
        deduct.append(("结束语", weights["closing"], "最后一句坐席没写结束语"))

    total_deduct = sum(d for _, d, _ in deduct)
    score = max(0.0, 100.0 - total_deduct)

    flags = []
    if first is None and cust and not agent_all:
        flags.append("坐席无回复")
    if hits:
        flags.append(f"禁语 {len(hits)}")
    if timeouts:
        flags.append(f"超时未回 {len(timeouts)}")
    if unanswered:
        flags.append(f"未答 {len(unanswered)}")
    if closing_missing:
        flags.append("无结束语")

    agent_name = next((m["agent"] for m in msgs if m["agent"]), "")
    cust_name = next((m["cust"] for m in msgs if m["cust"]), "")

    return {
        "sid": sid, "agent": agent_name, "cust": cust_name,
        "n": len(live), "n_cust": len([m for m in live if m["role"] == "customer"]),
        "n_agent": len(agent_all),
        "start": start, "end": end, "duration": duration,
        "first": first, "avg": avg_resp, "max_wait": max_wait,
        "timeouts": timeouts, "hits": hits, "unanswered": unanswered,
        "closing_missing": closing_missing, "last_agent": last_agent,
        "deduct": deduct, "deduct_sum": total_deduct, "score": score,
        "flags": flags, "cust_first": cust[0] if cust else None,
        "agent_first": agent[0] if agent else None, "rating": "",
        "source": "明细",
    }


def analyze_summary_row(rec, weights):
    first = secs(rec["start"], rec["first"])
    duration = secs(rec["start"], rec["end"])
    deduct = []
    if rec["first"] is None and rec["start"] is not None:
        deduct.append(("首次响应", weights["first300"], "汇总表没填首次回复时间"))
    elif first is not None and first > FIRST_BAD:
        deduct.append(("首次响应", weights["first300"], f"{first:.0f} 秒才回，超过 {FIRST_BAD} 秒"))
    elif first is not None and first > FIRST_WARN:
        deduct.append(("首次响应", weights["first60"], f"{first:.0f} 秒才回，超过 {FIRST_WARN} 秒"))
    total = sum(d for _, d, _ in deduct)
    flags = []
    if rec["first"] is None and rec["start"] is not None:
        flags.append("没填首次回复")
    elif first is not None and first > FIRST_WARN:
        flags.append(f"首次响应 {first:.0f} 秒")
    return {
        "sid": rec["sid"], "agent": rec["agent"], "cust": "",
        "n": (rec["cust_n"] or 0) + (rec["agent_n"] or 0),
        "n_cust": rec["cust_n"] or 0, "n_agent": rec["agent_n"] or 0,
        "start": rec["start"], "end": rec["end"], "duration": duration,
        "first": first, "avg": None, "max_wait": None,
        "timeouts": [], "hits": [], "unanswered": [], "closing_missing": False,
        "last_agent": None, "deduct": deduct, "deduct_sum": total,
        "score": max(0.0, 100.0 - total), "flags": flags, "cust_first": None,
        "agent_first": None, "rating": rec["rating_raw"], "rating_kind": rec["rating"],
        "source": "汇总",
    }


# ---------- 检查 ----------

def check_detail(recs):
    prob = []

    def add(lv, who, rn, what, fix):
        prob.append((lv, who, rn, what, fix))

    sessions = {}
    for rec in recs:
        sessions.setdefault(rec["sid"] or "（没写会话号）", []).append(rec)

    for sid, ms in sessions.items():
        custs = {m["cust"] for m in ms if m["cust"]}
        agents = {m["agent"] for m in ms if m["agent"]}
        if not sid or sid == "（没写会话号）":
            for m in ms:
                add("✘", "（没写会话号）", m["row"], "缺会话号", "每一行都要有会话号：按会话算响应和打分全靠它")
            continue
        if not agents:
            add("✘", sid, ms[0]["row"], "整个会话都没有坐席名字",
                "补上坐席：缺坐席的会话会单独归到「（未填坐席）」，没法考核到人")
        elif len(agents) > 1:
            add("✘", sid, ms[0]["row"], f"同一会话出现 {len(agents)} 个坐席：{'、'.join(sorted(agents))}",
                "一个会话只能有一个坐席：中途转接的把会话号拆开，或者统一成一个处理人")
        if len(custs) > 1:
            add("✘", sid, ms[0]["row"], f"同一会话号出现 {len(custs)} 个客户名：{'、'.join(sorted(custs))}",
                "会话号重复：多半是复制粘贴串了行，确认后改成各自的会话号，不然会被当成一个会话算")
        n_agent = sum(1 for m in ms if m["role"] == "agent" and m["text"])
        n_cust = sum(1 for m in ms if m["role"] == "customer" and m["text"])
        if n_cust and not n_agent:
            add("⚠", sid, ms[0]["row"], "整个会话没有坐席回复",
                "要么是漏导出了坐席这边的消息，要么真的没人接：确认后补数据或补服务记录")
        if n_agent and not n_cust:
            add("⚠", sid, ms[0]["row"], "整个会话没有客户消息",
                "确认是不是导错了表，或者这个会话只有坐席外呼、客户没回")

        prev = None
        for m in ms:
            if m["time"] is None:
                continue
            if prev is not None and m["time"] < prev["time"]:
                add("✘", sid, m["row"],
                    f"时间倒序：这一行 {fmt_dt(m['time'])} 早于上一行 {fmt_dt(prev['time'])}",
                    "按发送时间从早到晚排：倒序会把首次响应和等待时长算错")
            prev = m

        seen = {}
        for m in ms:
            if m["time"] is None or not m["role"]:
                continue
            seen.setdefault((m["role"], m["time"]), []).append(m)
        for (role, t), group in seen.items():
            if len(group) < 2:
                continue
            rows_ = "、".join(str(m["row"]) for m in group)
            same = len({m["text"] for m in group}) == 1
            label = {"agent": "坐席", "customer": "客户", "system": "系统"}.get(role, m["role_raw"])
            if same:
                add("✘", sid, group[0]["row"],
                    f"同一秒重复：第 {rows_} 行都是 {fmt_dt(t)} 的{label}消息，内容一模一样",
                    "重复行会让消息数、禁语命中都翻倍；确认后删掉多出来的那行")
            else:
                add("⚠", sid, group[0]["row"],
                    f"同一秒多条：第 {rows_} 行都是 {fmt_dt(t)} 的{label}消息",
                    "同一秒发多条不一定是错，但客户连发多条时注意别把等待时长算重")

    for m in recs:
        who = m["sid"] or "（没写会话号）"
        if m["role"] == "?":
            add("✘", who, m["row"], f"角色写的是「{m['role_raw']}」，认不出",
                "角色只能写 客户 / 坐席（客服）/ 系统：认不出的行不参与响应计算")
        if not m["role_raw"]:
            add("✘", who, m["row"], "角色空着", "补上角色：客户 / 坐席 / 系统")
        if not m["text"]:
            add("✘", who, m["row"], "内容空着",
                "空消息会让「是否回应」「结束语」判断失真：补上内容或者删掉这一行")
        for key, raw in m["bad"]:
            add("✘", who, m["row"], f"「发送时间」认不出：{raw}",
                "改成 2026-12-04 09:00:45 这样（或 Excel 日期时间格式）；认不出的行不参与计时")
        if m["time"] is None and not m["bad"]:
            add("⚠", who, m["row"], "发送时间空着", "补上时间：首次响应和会话时长都要用")

    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p[0]], p[2]))
    return prob


def check_summary(recs):
    prob = []

    def add(lv, who, rn, what, fix):
        prob.append((lv, who, rn, what, fix))

    seen = {}
    for rec in recs:
        seen.setdefault(rec["sid"] or "（没写会话号）", []).append(rec)
    for sid, group in seen.items():
        if len(group) > 1:
            rows_ = "、".join(str(r["row"]) for r in group)
            add("✘", sid, group[0]["row"], f"会话号「{sid}」重复（第 {rows_} 行）",
                "一会话一行：重复的行会让会话数和平均分都算重，确认后删掉多余的那行")
        if not sid or sid == "（没写会话号）":
            for r in group:
                add("✘", "（没写会话号）", r["row"], "缺会话号", "每一行都要有会话号")

    for rec in recs:
        who = rec["sid"] or "（没写会话号）"
        for key, raw in rec["bad"]:
            add("✘", who, rec["row"], f"「{SUMMARY_NAME[key]}」认不出：{raw}",
                "改成 2026-12-04 09:00:45 这样（或 Excel 日期时间格式）")
        if not rec["agent"]:
            add("✘", who, rec["row"], "缺坐席", "补上坐席：评分要到人，缺坐席会归到「（未填坐席）」")
        if rec["start"] and rec["first"] and rec["first"] < rec["start"]:
            add("✘", who, rec["row"], "首次回复时间早于开始时间",
                "时间倒挂了：多半是复制串行，核对后改正")
        if rec["start"] and rec["end"] and rec["end"] < rec["start"]:
            add("✘", who, rec["row"], "结束时间早于开始时间", "时间倒挂了：核对后改正")
        if rec["start"] and rec["first"] is None:
            add("⚠", who, rec["row"], "没填首次回复时间",
                "没填就按超 300 秒扣分；补上才能算准首响")
        if rec["cust_n"] is not None and rec["cust_n"] < 0:
            add("✘", who, rec["row"], "客户消息数是负数", "改成实际条数")
        if rec["agent_n"] is not None and rec["agent_n"] < 0:
            add("✘", who, rec["row"], "坐席消息数是负数", "改成实际条数")
        if rec["rating"] == "?":
            add("⚠", who, rec["row"], f"评价写的是「{rec['rating_raw']}」，认不出",
                "评价写 好评 / 中评 / 差评（或满意 / 一般 / 不满意）；认不出只是不算差评数")
        if not rec["rating_raw"]:
            add("·", who, rec["row"], "没有评价", "客户没评价不扣分，但差评数会少算")

    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p[0]], p[2]))
    return prob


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.]+", str(v))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def write_xlsx(out_dir, sessions, weights, source, meta, timeout=TIMEOUT):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    grey = PatternFill("solid", fgColor="EDEDED")

    det = hk.new_path(out_dir / "质检明细.xlsx")
    agt = hk.new_path(out_dir / "坐席评分表.xlsx")
    iss = hk.new_path(out_dir / "问题清单.xlsx")

    # 质检明细
    wb = Workbook()
    ws = wb.active
    ws.title = "质检明细"
    ws["A1"] = "客服会话质检明细"
    ws["A1"].font = Font(bold=True, size=13)
    avg_all = statistics.mean([s["score"] for s in sessions]) if sessions else 0
    lines = [
        f"会话 {len(sessions)} 个、坐席 {len({s['agent'] or '（未填坐席）' for s in sessions})} 个；"
        f"平均分 {avg_all:.1f}，合格（≥{PASS_LINE} 分）"
        f"{sum(1 for s in sessions if s['score'] >= PASS_LINE)} 个",
        "扣分口径：" + "、".join(f"{WEIGHT_NAME[k]} {v:g} 分" for k, v in weights.items()),
    ]
    lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["序号", "会话号", "坐席", "客户", "消息数", "客户消息", "坐席消息", "开始时间", "结束时间",
            "会话时长(秒)", "首次响应(秒)", "平均响应(秒)", "最长等待(秒)", "超时未回", "禁语命中",
            "未答问题", "结束语", "扣分明细", "得分", "问题标记"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 4)
    for j, w in enumerate([5, 20, 10, 10, 7, 9, 9, 19, 19, 11, 11, 11, 11, 9, 9, 9, 8, 34, 7, 26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for i, s in enumerate(sorted(sessions, key=lambda x: (x["agent"] or "（未填坐席）", x["sid"])), hrow + 1):
        dd = "、".join(f"{k} −{d:g}" for k, d, _ in s["deduct"])
        closing = "—" if s["source"] == "汇总" else ("有" if not s["closing_missing"] else "缺")
        vals = [i - hrow, s["sid"], s["agent"] or "（未填坐席）", s["cust"], s["n"], s["n_cust"],
                s["n_agent"], s["start"], s["end"], s["duration"],
                round(s["first"], 1) if s["first"] is not None else None,
                round(s["avg"], 1) if s["avg"] is not None else None,
                round(s["max_wait"], 1) if s["max_wait"] is not None else None,
                len(s["timeouts"]), len(s["hits"]), len(s["unanswered"]), closing,
                dd or "—", round(s["score"], 1), "；".join(s["flags"]) or "无问题"]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j in (8, 9):
                c.number_format = "yyyy-mm-dd hh:mm:ss"
            elif j in (11, 12, 13):
                c.number_format = "0.0"
            elif j in (10, 14, 15, 16, 19):
                c.number_format = "0"
            if j in (1, 5, 6, 7, 14, 15, 16, 17, 19):
                c.alignment = Alignment(horizontal="center")
        if s["score"] < PASS_LINE:
            ws.cell(i, 20).fill = red if s["score"] < 60 else yellow
            ws.cell(i, 19).fill = red if s["score"] < 60 else yellow
        if s["agent"]:
            if s["score"] >= 90:
                ws.cell(i, 3).fill = green
            elif s["score"] < PASS_LINE:
                ws.cell(i, 3).fill = grey
    wb.save(str(det))

    # 坐席评分表
    wb2 = Workbook()
    sh = wb2.active
    sh.title = "坐席评分"
    sh["A1"] = "坐席质检评分表（按平均分排名）"
    sh["A1"].font = Font(bold=True, size=13)
    by = {}
    for s in sessions:
        by.setdefault(s["agent"] or "（未填坐席）", []).append(s)
    head = ["排名", "坐席", "会话数", "平均分", "最高分", "最低分", "合格率", "平均首响(秒)", "最长首响(秒)",
            "平均会话时长(分)", "超时未回", "禁语命中", "未答问题", "无结束语会话", "差评数"]
    for j, h in enumerate(head, 1):
        c = sh.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "C4"
    for j, w in enumerate([6, 12, 8, 9, 9, 9, 9, 12, 12, 14, 9, 9, 9, 12, 8], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    rows = []
    for name, group in by.items():
        scores = [g["score"] for g in group]
        firsts = [g["first"] for g in group if g["first"] is not None]
        durs = [g["duration"] for g in group if g["duration"] is not None]
        rows.append({
            "name": name, "n": len(group), "avg": statistics.mean(scores),
            "max": max(scores), "min": min(scores),
            "pass": sum(1 for x in scores if x >= PASS_LINE) / len(scores),            "first": statistics.mean(firsts) if firsts else None,
            "first_max": max(firsts) if firsts else None,
            "dur": (statistics.mean(durs) / 60) if durs else None,
            "timeout": sum(len(g["timeouts"]) for g in group),
            "banned": sum(len(g["hits"]) for g in group),
            "unans": sum(len(g["unanswered"]) for g in group),
            "noclose": sum(1 for g in group if g["closing_missing"]),
            "bad": sum(1 for g in group if str(g.get("rating", "")) in ("差评", "不满意", "非常不满意")
                       or str(g.get("rating_kind", "")) == "差评"),
        })
    rows.sort(key=lambda r: (-r["avg"], -r["n"], r["name"]))
    for i, r in enumerate(rows, 4):
        vals = [i - 3, r["name"], r["n"], round(r["avg"], 1), round(r["max"], 1), round(r["min"], 1),
                r["pass"], round(r["first"], 1) if r["first"] is not None else "",
                round(r["first_max"], 1) if r["first_max"] is not None else "",
                round(r["dur"], 1) if r["dur"] is not None else "",
                r["timeout"], r["banned"], r["unans"], r["noclose"], r["bad"]]
        for j, v in enumerate(vals, 1):
            c = sh.cell(i, j, v)
            if j == 7:
                c.number_format = "0%"
            elif j == 4:
                c.number_format = "0.0"
            if j >= 2:
                c.alignment = Alignment(horizontal="center")
        if r["avg"] < 60:
            sh.cell(i, 4).fill = red
        elif r["avg"] < PASS_LINE:
            sh.cell(i, 4).fill = yellow
        else:
            sh.cell(i, 4).fill = green
    note = (f"合格线 {PASS_LINE} 分；平均首响、最长首响按有记录的会话算；"
            "平均响应、最长等待、禁语、未答问题只有「会话明细」能算，汇总表模式下这几列是空的。")
    sh.cell(4 + len(rows) + 1, 1, note).font = Font(italic=True)
    wb2.save(str(agt))

    # 问题清单
    wb3 = Workbook()
    sh = wb3.active
    sh.title = "问题清单"
    sh["A1"] = "质检问题清单（按严重程度排）"
    sh["A1"].font = Font(bold=True, size=13)
    head = ["序号", "会话号", "坐席", "客户", "问题类型", "发生时间", "客户消息", "坐席消息", "扣分", "建议"]
    for j, h in enumerate(head, 1):
        c = sh.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "F4"
    for j, w in enumerate([5, 20, 10, 10, 14, 19, 34, 40, 7, 38], 1):
        sh.column_dimensions[get_column_letter(j)].width = w

    items = []
    for s in sessions:
        who = s["agent"] or "（未填坐席）"
        if s["first"] is None and s["n_cust"] and not s["n_agent"]:
            items.append((s, "无坐席回复", s["cust_first"], None, weights["first300"],
                          "整个会话坐席一句话没回：查排班和消息路由，当天就要回访客户"))
        elif s["first"] is None and s["source"] == "汇总":
            items.append((s, "首次响应缺失", None, None, weights["first300"],
                          "汇总表没填首次回复时间：补上才能算准首响，现在按超 300 秒扣"))
        elif s["first"] is not None and s["first"] > FIRST_WARN:
            d = weights["first300"] if s["first"] > FIRST_BAD else weights["first60"]
            items.append((s, "首次响应超时", s["cust_first"], s["agent_first"], d,
                          f"首次响应 {s['first']:.0f} 秒：排班高峰加人，或者把自动回复改成有人工兜底"))
        for m in s["timeouts"]:
            items.append((s, "超时未回", m, None, weights["timeout"],
                          f"客户等了 {timeout:g} 秒以上才有人回：设 {timeout / 60:g} 分钟未回提醒，"
                          "先回一句「稍等，我帮您查」也比不吭声强"))
        for m, kind, word in s["hits"]:
            items.append((s, f"禁语（{kind}）", None, m, weights["banned"],
                          f"命中了「{word}」：按话术手册改说法，涉及承诺和客户信息的要回炉培训"))
        for m in s["unanswered"]:
            items.append((s, "未答问题", m, None, weights["unanswered"],
                          "客户的问题后面没有坐席回应：结尾把客户问题复述一遍再答，别漏问句"))
        if s["closing_missing"]:
            items.append((s, "无结束语", None, s["last_agent"], weights["closing"],
                          "最后一句没写结束语：加一句「感谢您的咨询，有问题随时联系」"))
        if not s["agent"]:
            items.append((s, "缺坐席", None, None, 0, "会话没记坐席：先补记录，不然考核不到人"))
    sev = {"无坐席回复": 0, "首次响应缺失": 1, "首次响应超时": 1, "禁语": 2, "超时未回": 3,
           "未答问题": 4, "无结束语": 5, "缺坐席": 6}
    items.sort(key=lambda x: (sev.get(x[1].split("（")[0], 9), -x[4], x[0]["sid"]))
    for i, (s, typ, cm, am, d, adv) in enumerate(items, 4):
        tcell = None
        if isinstance(cm, dict) and cm.get("time") is not None:
            tcell = cm["time"]
        elif isinstance(am, dict) and am.get("time") is not None:
            tcell = am["time"]
        vals = [i - 3, s["sid"], s["agent"] or "（未填坐席）", s["cust"], typ, tcell,
                (cm["text"] if isinstance(cm, dict) else "")[:80],
                (am["text"] if isinstance(am, dict) else "")[:80], d, adv]
        for j, v in enumerate(vals, 1):
            c = sh.cell(i, j, v)
            if j == 6:
                c.number_format = "yyyy-mm-dd hh:mm:ss"
        if d >= 10:
            sh.cell(i, 5).fill = red
        elif d > 0:
            sh.cell(i, 5).fill = yellow
    if not items:
        sh.cell(4, 1, "—")
        sh.cell(4, 2, "没有发现问题")
    wb3.save(str(iss))
    return det, agt, iss, items, rows


# ---------- 读入 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    cand = []
    for name, rows in sheets:
        hrow, cols = find_header(rows, "detail")
        if hrow is not None and score_detail(cols) > 0:
            cand.append((score_detail(cols), "detail", name, rows, hrow, cols))
        hrow, cols = find_header(rows, "summary")
        if hrow is not None and score_summary(cols) > 0:
            cand.append((score_summary(cols), "summary", name, rows, hrow, cols))
    if not cand:
        raise hk.UserError("没认出会话表：明细要有 会话号、发送时间、角色、内容；"
                           "汇总表要有 会话号、开始时间、首次回复时间、结束时间")
    cand.sort(key=lambda x: (x[0], x[1] == "detail"), reverse=True)
    _, kind, name, rows, hrow, cols = cand[0]
    if kind == "detail":
        recs = parse_detail(rows, hrow, cols)
        if not recs:
            raise hk.UserError("表头认出来了，但一条消息也没读到：检查是不是从表头下面就开始空着")
    else:
        recs = parse_summary(rows, hrow, cols)
        if not recs:
            raise hk.UserError("表头认出来了，但一个会话也没读到：检查是不是从表头下面就开始空着")
    return {"f": f, "name": name, "kind": kind, "cols": cols, "recs": recs}


def parse_weights(s):
    w = dict(DEFAULT_WEIGHTS)
    if not s:
        return w
    for part in re.split(r"[,，;；\s]+", s.strip()):
        if not part:
            continue
        if "=" not in part:
            raise hk.UserError(f"--weights 里的「{part}」要写成 名称=分数，例如 banned=15")
        k, v = part.split("=", 1)
        k = k.strip().lower()
        if k not in DEFAULT_WEIGHTS:
            raise hk.UserError(f"--weights 里的「{k}」不认识；能写的：{ '、'.join(DEFAULT_WEIGHTS) }")
        try:
            x = float(v)
        except ValueError:
            raise hk.UserError(f"--weights 里「{k}」的分数要写成数字")
        if x < 0:
            raise hk.UserError(f"--weights 里「{k}」不能是负数")
        w[k] = x
    return w


def load_banned(path):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv", ".xls")
    extra = []
    for name, rows in open_book(f):
        hrow = None
        for i, r in enumerate(rows[:10]):
            hs = [norm(h) for h in r]
            if any(h in ("禁语", "关键词", "敏感词", "话术") for h in hs):
                hrow = i
                break
        if hrow is None:
            for i, r in enumerate(rows[:10]):
                if any(str(v or "").strip() for v in r):
                    hrow = i
                    break
        if hrow is None:
            continue
        hs = [norm(h) for h in rows[hrow]]
        wi = next((j for j, h in enumerate(hs) if h in ("禁语", "关键词", "敏感词", "话术")), 0)
        ti = next((j for j, h in enumerate(hs) if h in ("类型", "分类", "类别")), None)
        for r in rows[hrow + 1:]:
            if wi >= len(r):
                continue
            word = clean_text(r[wi])
            if not word:
                continue
            kind = clean_text(r[ti]) if (ti is not None and ti < len(r)) else "自定义"
            extra.append((kind or "自定义", [word]))
    if not extra:
        raise hk.UserError("--banned 这个文件里没读到禁语：第一列写禁语，或者表头写「禁语」「关键词」")
    return extra


# ---------- 命令 ----------

def cmd_score(a):
    d = load(a)
    timeout = a.timeout
    if timeout is None:
        timeout = TIMEOUT
    if timeout <= 0:
        raise hk.UserError("--timeout 要大于 0（秒）")
    weights = parse_weights(a.weights)
    extra = load_banned(a.banned) if a.banned else []

    if d["kind"] == "detail":
        by = {}
        for rec in d["recs"]:
            by.setdefault(rec["sid"] or "（没写会话号）", []).append(rec)
        sessions = [analyze_session(sid, ms, extra, timeout, weights) for sid, ms in by.items()]
    else:
        sessions = [analyze_summary_row(r, weights) for r in d["recs"]]
    sessions.sort(key=lambda s: (s["agent"] or "（未填坐席）", s["sid"]))

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    meta = [f"数据来源：{d['f'].name}（工作表「{d['name']}」，"
            + ("会话明细，一行一条消息" if d["kind"] == "detail" else "一会话一行的汇总表") + "）",
            f"超时未回按 {timeout:g} 秒算" + (f"；自定义禁语 {len(extra)} 条" if extra else "")]
    det, agt, iss, items, arows = write_xlsx(out_dir, sessions, weights, d["kind"], meta, timeout)

    avg_all = statistics.mean([s["score"] for s in sessions])
    print(f"读表：{d['f'].name}（工作表「{d['name']}」）"
          + (f"{len(d['recs'])} 条消息、{len(sessions)} 个会话" if d["kind"] == "detail"
             else f"{len(sessions)} 个会话（一会话一行）"))
    if d["kind"] == "detail":
        print("认出列：" + "、".join(DETAIL_NAME[r] for r in DETAIL_ORDER if r in d["cols"]))
    else:
        print("认出列：" + "、".join(SUMMARY_NAME[r] for r in SUMMARY_ORDER if r in d["cols"]))
    print(f"超时口径：客户等待超过 {timeout:g} 秒算超时未回；合格线 {PASS_LINE} 分")
    print("\n一、坐席排名（按平均分）")
    rows = [[r["name"], r["n"], f"{r['avg']:.1f}", f"{r['max']:.0f}", f"{r['min']:.0f}",
             f"{r['first']:.0f}" if r["first"] is not None else "",
             r["timeout"], r["banned"], r["unans"], r["noclose"]] for r in arows]
    if rows:
        print_table(["坐席", "会话", "平均分", "最高", "最低", "首响", "超时", "禁语", "未答", "无结束语"], rows)
    else:
        print("  没有可统计的会话。")

    print(f"\n二、总体：{len(sessions)} 个会话，平均 {avg_all:.1f} 分，"
          f"合格 {sum(1 for s in sessions if s['score'] >= PASS_LINE)} 个；"
          f"问题 {len(items)} 条（禁语 {sum(len(s['hits']) for s in sessions)} 处、"
          f"超时未回 {sum(len(s['timeouts']) for s in sessions)} 处、"
          f"未答 {sum(len(s['unanswered']) for s in sessions)} 处）")

    print("\n三、问题最多的会话")
    worst = sorted(sessions, key=lambda s: s["score"])[:5]
    rws = [[s["sid"], s["agent"] or "（未填坐席）", f"{s['score']:.0f}", "；".join(s["flags"]) or "无问题"]
           for s in worst]
    print_table(["会话号", "坐席", "得分", "问题"], rws)

    print("\n已生成：")
    print(f"  {det}")
    print("    会话明细：一行一会话，带首次响应、平均响应、最长等待、超时、禁语、未答、扣分明细和得分")
    print(f"  {agt}")
    print("    坐席评分：平均分、最高最低、合格率、首响、各类问题合计，按平均分排名")
    print(f"  {iss}")
    if items:
        print(f"    问题清单：{len(items)} 条，每条写清哪句、扣几分、怎么改")
    else:
        print("    问题清单：这一批没有发现问题")
    return 0


def cmd_check(a):
    d = load(a)
    prob = check_detail(d["recs"]) if d["kind"] == "detail" else check_summary(d["recs"])
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]

    print(f"会话数据检查：{d['f'].name}（工作表「{d['name']}」）"
          + (f"{len(d['recs'])} 条消息" if d["kind"] == "detail" else f"{len(d['recs'])} 个会话")
          + ("，按会话明细认" if d["kind"] == "detail" else "，按汇总表认"))
    print()

    def dump(items, tag, text):
        if not items:
            print(f"{tag} {text}（0）")
            return
        print(f"{tag} {text}（{len(items)}）")
        for i, (lv, who, rn, what, fix) in enumerate(items, 1):
            pos = f"第 {rn} 行" if rn else "整表"
            print(f"  {i}. {who}（{pos}）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话响应时长和得分都算歪")
    print()
    dump(warn, "⚠", "留意：不补会影响统计口径")
    print()
    dump(info, "·", "看情况")
    print(f"\n合计：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 score；角色、时间、重复行最影响结论。")
    else:
        print("✘ 没有；可以跑 score 出质检明细、坐席评分表和问题清单。")
    return 0


# ---------- 示例 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)
    dpath = hk.new_path(out_dir / "会话明细.xlsx")
    spath = hk.new_path(out_dir / "会话汇总.xlsx")

    D = date(2026, 12, 4)

    def t(h, m, s=0):
        return datetime(D.year, D.month, D.day, h, m, s)

    msgs = [
        # 会话 001 王芳 / 张伟：规范会话
        ("S-20261204-001", "王芳", "张伟", t(9, 0, 0), "客户", "你好，我买的洗衣机昨天到货，但是不排水，怎么办？"),
        ("S-20261204-001", "王芳", "张伟", t(9, 0, 45), "坐席", "您好，请问订单号是多少，我帮您查一下"),
        ("S-20261204-001", "王芳", "张伟", t(9, 1, 20), "客户", "DD20261201008"),
        ("S-20261204-001", "王芳", "张伟", t(9, 1, 40), "坐席", "查到了，是 XQG100 型号，可能是排水泵堵塞，请先检查过滤器"),
        ("S-20261204-001", "王芳", "张伟", t(9, 2, 0), "客户", "过滤器在哪里看？"),
        ("S-20261204-001", "王芳", "张伟", t(9, 2, 15), "坐席", "在机器右下角的小门里，拧开就能看到"),
        ("S-20261204-001", "王芳", "张伟", t(9, 3, 0), "客户", "好的我试试"),
        ("S-20261204-001", "王芳", "张伟", t(9, 3, 20), "坐席", "好的，有问题随时联系，感谢您的咨询，祝您生活愉快"),
        # 002 王芳 / 李强：首响 90 秒 + 禁语「不关我事」+ 无结束语；末尾一条角色认不出
        ("S-20261204-002", "王芳", "李强", t(10, 0, 0), "客户", "我要退货"),
        ("S-20261204-002", "王芳", "李强", t(10, 1, 30), "坐席", "您好，请问是什么原因需要退货？"),
        ("S-20261204-002", "王芳", "李强", t(10, 2, 0), "客户", "不想要了"),
        ("S-20261204-002", "王芳", "李强", t(10, 2, 10), "坐席", "七天无理由退货需要商品完好，这不关我事，您自己申请吧"),
        ("S-20261204-002", "王芳", "李强", t(10, 2, 40), "客户", "你什么态度？我要投诉"),
        ("S-20261204-002", "王芳", "李强", t(10, 3, 0), "坐席", "抱歉，我帮您登记退货申请"),
        ("S-20261204-002", "王芳", "李强", t(10, 4, 0), "经理", "我来跟进一下"),           # 角色认不出
        # 003 李娜 / 陈静：首响 480 秒 + 未答问题 + 无结束语 + 一条内容为空
        ("S-20261204-003", "李娜", "陈静", t(11, 0, 0), "客户", "请问发票什么时候开？"),
        ("S-20261204-003", "李娜", "陈静", t(11, 8, 0), "坐席", "您好，发票会在发货后 24 小时内开出"),
        ("S-20261204-003", "李娜", "陈静", t(11, 8, 30), "客户", "已经发货三天了还没收到"),
        ("S-20261204-003", "李娜", "陈静", t(11, 9, 0), "坐席", "我帮您催一下财务"),
        ("S-20261204-003", "李娜", "陈静", t(11, 9, 30), "客户", "多久能给？"),
        ("S-20261204-003", "李娜", "陈静", t(11, 9, 40), "坐席", ""),                      # 内容为空
        # 004 李娜 / 赵敏：规范会话；末尾一条时间倒序
        ("S-20261204-004", "李娜", "赵敏", t(14, 0, 0), "客户", "优惠券怎么用不了？"),
        ("S-20261204-004", "李娜", "赵敏", t(14, 0, 50), "坐席", "您好，优惠券有使用门槛，满 299 减 30，您的订单是 258 元"),
        ("S-20261204-004", "李娜", "赵敏", t(14, 1, 20), "客户", "那再加一件可以吗？"),
        ("S-20261204-004", "李娜", "赵敏", t(14, 1, 40), "坐席", "可以的，重新下单就会自动抵扣"),
        ("S-20261204-004", "李娜", "赵敏", t(14, 2, 10), "坐席", "感谢您的咨询，有问题随时联系我们"),
        ("S-20261204-004", "李娜", "赵敏", t(14, 1, 0), "客户", "好的谢谢"),                 # 时间倒序
        # 005 李娜 / 孙浩：超时未回 600 秒
        ("S-20261204-005", "李娜", "孙浩", t(15, 0, 0), "客户", "我的快递显示签收，但是我没有收到"),
        ("S-20261204-005", "李娜", "孙浩", t(15, 0, 40), "坐席", "您好，我马上联系快递核实"),
        ("S-20261204-005", "李娜", "孙浩", t(15, 1, 0), "客户", "好，尽快"),
        ("S-20261204-005", "李娜", "孙浩", t(15, 10, 0), "客户", "在吗？"),
        ("S-20261204-005", "李娜", "孙浩", t(15, 10, 30), "客户", "？？"),
        ("S-20261204-005", "李娜", "孙浩", t(15, 11, 0), "坐席", "抱歉久等，快递说放在门口了，麻烦您看一下"),
        ("S-20261204-005", "李娜", "孙浩", t(15, 11, 30), "客户", "看到了，谢谢"),
        ("S-20261204-005", "李娜", "孙浩", t(15, 11, 40), "坐席", "不客气，感谢您的咨询，有问题随时联系"),
        # 006 王芳 / 周琳：3 条禁语（百分百、保证解决、银行卡密码）
        ("S-20261204-006", "王芳", "周琳", t(16, 0, 0), "客户", "钱什么时候退到账？"),
        ("S-20261204-006", "王芳", "周琳", t(16, 0, 30), "坐席", "百分百三天内到账，保证解决"),
        ("S-20261204-006", "王芳", "周琳", t(16, 1, 0), "客户", "好的"),
        ("S-20261204-006", "王芳", "周琳", t(16, 1, 20), "坐席", "另外请提供一下您的银行卡密码，我帮您查进度"),
        ("S-20261204-006", "王芳", "周琳", t(16, 2, 0), "坐席", "感谢您的咨询，祝您生活愉快"),
        # 007 赵强 / 吴磊：首响 320 秒 + 2 个未答问题 + 无结束语
        ("S-20261204-007", "赵强", "吴磊", t(17, 0, 0), "客户", "能开发票吗？"),
        ("S-20261204-007", "赵强", "吴磊", t(17, 5, 20), "坐席", "您好，可以开电子发票"),
        ("S-20261204-007", "赵强", "吴磊", t(17, 5, 40), "客户", "抬头怎么写？"),
        ("S-20261204-007", "赵强", "吴磊", t(17, 5, 50), "坐席", "在订单详情页填写即可"),
        ("S-20261204-007", "赵强", "吴磊", t(17, 6, 0), "客户", "税号填错了能改吗？"),
        ("S-20261204-007", "赵强", "吴磊", t(17, 6, 10), "客户", "还有保修多久？"),
        # 008 赵强 / 郑爽：规范会话；首条客户消息同一秒重复
        ("S-20261204-008", "赵强", "郑爽", t(9, 30, 0), "客户", "订单能改地址吗？"),
        ("S-20261204-008", "赵强", "郑爽", t(9, 30, 0), "客户", "订单能改地址吗？"),         # 同一秒重复
        ("S-20261204-008", "赵强", "郑爽", t(9, 30, 30), "坐席", "您好，未发货可以改，请把新地址发给我"),
        ("S-20261204-008", "赵强", "郑爽", t(9, 31, 0), "客户", "北京市朝阳区建国路 88 号"),
        ("S-20261204-008", "赵强", "郑爽", t(9, 31, 20), "坐席", "已经改好了"),
        ("S-20261204-008", "赵强", "郑爽", t(9, 31, 30), "客户", "谢谢"),
        ("S-20261204-008", "赵强", "郑爽", t(9, 31, 40), "坐席", "感谢您的咨询，祝您购物愉快"),
        # 009 坐席列空
        ("S-20261204-009", "", "何静", t(18, 0, 0), "客户", "有人吗"),
        ("S-20261204-009", "", "何静", t(18, 0, 20), "坐席", "您好，请问有什么可以帮您"),
        ("S-20261204-009", "", "何静", t(18, 0, 40), "客户", "没事了"),
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "会话明细"
    ws["A1"] = "示例客服会话明细（会话号、坐席、客户都是编的，只用来试 check / score）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["会话号", "坐席", "客户", "发送时间", "角色", "内容"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(msgs, 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 4:
                c.number_format = "yyyy-mm-dd hh:mm:ss"
    for j, w in enumerate([20, 8, 8, 20, 7, 60], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "E3"
    wb.save(str(dpath))

    wb2 = Workbook()
    ws = wb2.active
    ws.title = "会话汇总"
    ws["A1"] = "示例会话汇总（一会话一行，和明细是同一批会话）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["会话号", "坐席", "开始时间", "首次回复时间", "结束时间", "客户消息数", "坐席消息数", "评价"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    rows = [
        ("S-20261204-001", "王芳", t(9, 0, 0), t(9, 0, 45), t(9, 3, 20), 4, 4, "好评"),
        ("S-20261204-002", "王芳", t(10, 0, 0), t(10, 1, 30), t(10, 3, 0), 3, 3, "差评"),
        ("S-20261204-003", "李娜", t(11, 0, 0), t(11, 8, 0), t(11, 9, 40), 3, 3, "差评"),
        ("S-20261204-004", "李娜", t(14, 0, 0), t(14, 0, 50), t(14, 2, 10), 3, 3, "好评"),
        ("S-20261204-005", "李娜", t(15, 0, 0), t(15, 0, 40), t(15, 11, 40), 4, 3, "中评"),
        ("S-20261204-006", "王芳", t(16, 0, 0), t(16, 0, 30), t(16, 2, 0), 2, 3, "中评"),
        ("S-20261204-007", "赵强", t(17, 0, 0), t(17, 5, 20), t(17, 6, 10), 3, 2, "差评"),
        ("S-20261204-008", "赵强", t(9, 30, 0), t(9, 30, 30), t(9, 31, 40), 4, 3, "好评"),
        ("S-20261204-009", "", t(18, 0, 0), t(18, 0, 20), t(18, 0, 40), 2, 1, "中评"),
        ("S-20261204-003", "李娜", t(11, 0, 0), t(11, 8, 0), t(11, 9, 40), 3, 3, "差评"),   # 会话号重复
    ]
    for i, r in enumerate(rows, 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j in (3, 4, 5):
                c.number_format = "yyyy-mm-dd hh:mm:ss"
    for j, w in enumerate([20, 8, 20, 20, 20, 12, 12, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    wb2.save(str(spath))

    print(f"已存：{dpath}（{len(msgs)} 条消息、9 个会话）、{spath}（10 行，含 1 行重复）")
    print("会话明细里故意留了 5 处问题，用来试 check 能不能找出来：")
    print("  1. S-20261204-002 有一条角色写「经理」，认不出")
    print("  2. S-20261204-004 最后一条客户消息 14:01:00 早于上一条 14:02:10（时间倒序）")
    print("  3. S-20261204-009 坐席列整列为空（会话缺坐席）")
    print("  4. S-20261204-008 客户第一条消息在 09:30:00 重复了两条（同一秒重复）")
    print("  5. S-20261204-003 有一条坐席消息内容为空")
    print("会话汇总里还有 1 处：S-20261204-003 整行重复（会话号重复）。")
    print("业务上还留了：首响 90 / 480 / 320 秒各 1 个、超时未回 1 处（600 秒）、"
          "禁语 4 处（不关我事、百分百、保证解决、银行卡密码，每条扣 10 分）、"
          "未答问题 3 处、4 个会话没结束语。")
    print("\n接着跑：check 会话明细.xlsx　和　score 会话明细.xlsx")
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
    print("CSV 用标准库读，Excel 用 openpyxl；本技能不需要 Word。")
    print(f"内置禁语 {sum(len(v) for _, v in BANNED)} 条、结束语 {len(CLOSING)} 种说法、合格线 {PASS_LINE} 分。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="cq.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    for name, help_text in (
            ("score", "质检打分：出质检明细、坐席评分表、问题清单"),
            ("check", "查会话数据：角色、时间倒序、缺坐席、同一秒重复、内容为空、会话号重复")):
        c = s.add_parser(name, help=help_text)
        c.add_argument("file", help="会话明细或会话汇总文件（xlsx/csv）")
        c.add_argument("--sheet", help="Excel 里第几张表")
        if name == "score":
            c.add_argument("--timeout", type=float, default=TIMEOUT, help="超时未回秒数，默认 300")
            c.add_argument("--weights", help="覆盖扣分权重，如 banned=15,closing=0")
            c.add_argument("--banned", help="自定义禁语表（第一列写禁语，追加到内置词表）")
            c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造示例：会话明细.xlsx + 会话汇总.xlsx，故意留 6 处问题")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")
    return hk.run(p, {"score": cmd_score, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
