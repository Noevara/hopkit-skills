"""非正常专利申请自查：读申请清单（申请号、申请人、申请日、发明名称、技术领域、代理机构、
发明人、状态），按申请人算 30 天 / 90 天窗口里的申请量，查名称去括号序号后雷同、
同批跨技术领域过多、发明人过少或整批重复、代理机构过度集中、申请号重复、申请日认不出；
出风险清单.xlsx、按申请人汇总.xlsx、汇总.xlsx。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import difflib
import io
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

DISCLAIM = ("非正常申请自查只按清单里的记录算：申请量按申请日排窗口，名称按去括号、序号、数字后的字面比，"
            "领域按表里写的那一列数。是不是非正常申请由审查部门认定，这里只是把可疑的挑出来先自查。")

WINDOW_DAYS = 30          # 默认的密集申请窗口
MAX_PER_WINDOW = 10       # 30 天内超过几件算超量
MAX_PER_90 = 30           # 90 天内超过几件算超量
SIM = 0.9                 # 名称相似度阈值
MAX_FIELDS = 4            # 同批最多几个技术领域
MAX_AGENCY_SHARE = 0.8    # 一家代理机构占比
MIN_REPEAT_BATCH = 3      # 少于几件不判发明人整批重复
MIN_AGENCY_BATCH = 3      # 申请人少于几件不判代理集中

# ---------- 表头 ----------

APP_ALIASES = {
    "aid": ("申请号", "专利申请号", "专利号", "申请编号", "申请号码", "申请流水号", "案号"),
    "applicant": ("申请人", "申请单位", "专利权人", "申请人名称", "企业名称", "委托方", "申请主体"),
    "date": ("申请日", "申请日期", "递交日", "提交日期", "受理日", "立案日", "申报日"),
    "title": ("发明名称", "名称", "专利名称", "发明创造名称", "技术名称", "标题", "案件名称"),
    "field": ("技术领域", "领域", "技术分类", "所属领域", "技术方向", "分类号", "IPC"),
    "agency": ("代理机构", "代理所", "专利代理机构", "委托代理机构", "代理单位", "代理事务所", "代理公司"),
    "inventors": ("发明人", "发明人姓名", "设计人", "发明人列表", "发明设计人", "发明者"),
    "status": ("状态", "申请状态", "案件状态", "法律状态", "当前状态", "进展情况"),
}
APP_ORDER = ["aid", "applicant", "date", "title", "field", "agency", "inventors", "status"]
APP_NAME = {"aid": "申请号", "applicant": "申请人", "date": "申请日", "title": "发明名称",
            "field": "技术领域", "agency": "代理机构", "inventors": "发明人", "status": "状态"}

STATUS_ALIASES = (
    ("受理", ("受理",)),
    ("公开", ("公开", "公布", "初审")),
    ("实审", ("实审", "实质审查", "审查中", "一通", "答复")),
    ("授权", ("授权", "有效", "维持")),
    ("驳回", ("驳回",)),
    ("撤回", ("撤回",)),
    ("放弃", ("放弃",)),
    ("无效", ("无效",)),
    ("终止", ("终止",)),
    ("复审", ("复审",)),
    ("分案", ("分案",)),
)

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)

STRIP_PUNCT = "()[]【】〔〕,，.。、-—_/\\|·*#:：;；'\"“”‘’~"
STRIP_TABLE = str.maketrans("", "", STRIP_PUNCT)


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


def score_app(cols):
    if "applicant" not in cols or "date" not in cols:
        return -1
    return (len(cols) + (2 if "title" in cols else 0) + (2 if "field" in cols else 0)
            + (2 if "aid" in cols else 0))


def find_app_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, APP_ALIASES, APP_ORDER)
        sc = score_app(cols)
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
                out.append((name, rows[:50000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


# ---------- 日期、名称 ----------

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


def name_key(s):
    """发明名称去括号、序号、数字、空格、标点后的骨架，用来比雷同。"""
    t = unicodedata.normalize("NFKC", str(s or ""))
    t = re.sub(r"\([^)]*\)|\[[^\]]*\]|【[^】]*】|〔[^〕]*〕", "", t)
    t = re.sub(r"\d+", "", t)
    t = re.sub(r"\s+", "", t)
    return t.translate(STRIP_TABLE)


def similar(a, b):
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    return difflib.SequenceMatcher(None, a, b).ratio()


def split_names(s):
    t = str(s or "").strip()
    if not t:
        return []
    t = re.sub(r"[、，,；;/／|]+", "、", t)
    out = []
    for p in t.split("、"):
        p = re.sub(r"\s+", "", p)
        p = re.sub(r"等\d*人?$", "", p)
        if p and p not in out:
            out.append(p)
    return out


def norm_status(s):
    t = norm(s)
    if not t:
        return None
    for canon, keys in STATUS_ALIASES:
        if any(k in t for k in keys):
            return canon
    return None


def fmt_d(d):
    return "" if d is None else d.isoformat()


def pct(x, empty="—"):
    return empty if x is None else f"{x * 100:.1f}%"


# ---------- 解析 ----------

def parse_apps(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        first = str(row[0] or "").strip() if row else ""
        if first.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        applicant = str(g("applicant") or "").strip()
        title = str(g("title") or "").strip()
        raw_date = g("date")
        d = parse_date(raw_date)
        if not applicant and not title and d is None:
            continue
        out.append({
            "row": i + 1,
            "aid": str(g("aid") or "").strip(),
            "applicant": applicant,
            "date": d,
            "raw_date": "" if raw_date is None else str(raw_date).strip(),
            "title": title,
            "field": str(g("field") or "").strip(),
            "agency": str(g("agency") or "").strip(),
            "inventors": split_names(g("inventors")),
            "raw_inventors": str(g("inventors") or "").strip(),
            "status": str(g("status") or "").strip(),
        })
    return out


# ---------- 计算 ----------

def windows(recs, days):
    """recs 已按申请日升序。产出 (i, j)：从第 i 件起 days 个自然日内（含当天）的那一段。"""
    j = 0
    for i in range(len(recs)):
        if j < i + 1:
            j = i + 1
        while j < len(recs) and (recs[j]["date"] - recs[i]["date"]).days < days:
            j += 1
        yield i, j


def best_window(recs, days, metric):
    """在所有滑动窗口里挑 metric 最大的那一段，返回 (值, i, j)。"""
    best = (None, 0, 0)
    for i, j in windows(recs, days):
        v = metric(recs[i:j])
        if best[0] is None or v > best[0]:
            best = (v, i, j)
    return best


def name_groups(recs, sim):
    """同一申请人内部：骨架相同或相似度 ≥ sim 的合成一组。"""
    n = len(recs)
    keys = [name_key(r["title"]) for r in recs]
    parent = list(range(n))

    def find(a):
        while parent[a] != a:
            parent[a] = parent[parent[a]]
            a = parent[a]
        return a

    for a in range(n):
        if not keys[a]:
            continue
        for b in range(a + 1, n):
            if not keys[b]:
                continue
            if keys[a] == keys[b] or similar(keys[a], keys[b]) >= sim:
                ra, rb = find(a), find(b)
                if ra != rb:
                    parent[rb] = ra
    bucket = {}
    for i in range(n):
        if keys[i]:
            bucket.setdefault(find(i), []).append(i)
    out = []
    for idx in bucket.values():
        if len(idx) < 2:
            continue
        ks = [keys[i] for i in idx]
        same = all(k == ks[0] for k in ks)
        lo = 1.0
        for a in range(len(ks)):
            for b in range(a + 1, len(ks)):
                lo = min(lo, similar(ks[a], ks[b]))
        out.append({
            "members": [recs[i] for i in idx],
            "key": min(ks, key=len),
            "same": same,
            "sim": 1.0 if same else lo,
        })
    out.sort(key=lambda g: (-len(g["members"]), g["key"]))
    return out


def refs_text(items, limit=6):
    names = [x.get("aid") or f"第{x['row']}行" for x in items]
    if len(names) <= limit:
        return "、".join(names)
    return "、".join(names[:limit]) + f" 等 {len(names)} 件"


def analyze(recs, opt):
    problems = []
    risks = []

    def risk(lv, who, typ, refs, basis, n=0):
        risks.append({"lv": lv, "who": who or "（未填申请人）", "type": typ,
                      "refs": refs, "basis": basis, "n": n})

    # ---- 逐件的数据检查 ----
    seen_aid = {}
    for r in recs:
        if not r["applicant"]:
            problems.append({"lv": "✘", "row": r["row"], "what": "缺申请人",
                             "fix": "补上申请人：申请节奏、名称雷同、代理集中都按申请人分组"})
        if r["date"] is None:
            problems.append({"lv": "✘", "row": r["row"], "what": f"申请日认不出：{r['raw_date'] or '（空）'}",
                             "fix": "改成 2026-03-01、2026/3/1、2026年3月1日、20260301 或 Excel 日期；"
                                    "日期用来排窗口，认不出就查不了申请节奏"})
        if not r["title"]:
            problems.append({"lv": "✘", "row": r["row"], "what": "缺发明名称",
                             "fix": "补上发明名称：名称雷同是自查里最直接的信号"})
        if not r["field"]:
            problems.append({"lv": "⚠", "row": r["row"], "what": "技术领域空着",
                             "fix": "补上技术领域（或 IPC 大类）：同批跨领域数按这一列算"})
        if not r["inventors"]:
            problems.append({"lv": "⚠", "row": r["row"], "what": "缺发明人",
                             "fix": "补上发明人，多位用顿号隔开：每一件至少要有 2 位"})
        if not r["agency"]:
            problems.append({"lv": "·", "row": r["row"], "what": "没写代理机构（自行申请）",
                             "fix": "自行申请可以不填；填了才好查代理集中"})
        st = norm_status(r["status"])
        r["status_canon"] = st
        if not r["status"]:
            problems.append({"lv": "⚠", "row": r["row"], "what": "状态空着",
                             "fix": "补上状态：受理、公开、实审、授权、驳回、撤回、终止等"})
        elif st is None:
            problems.append({"lv": "⚠", "row": r["row"], "what": f"状态不在枚举里：{r['status']}",
                             "fix": "改成受理 / 公开 / 实审 / 授权 / 驳回 / 撤回 / 放弃 / 无效 / 终止 / 复审 / 分案"})
        if r["aid"]:
            seen_aid.setdefault(norm(r["aid"]), []).append(r)

    for _aid, items in seen_aid.items():
        if len(items) > 1:
            rows = "、".join(str(x["row"]) for x in items)
            problems.append({"lv": "✘", "row": items[0]["row"],
                             "what": f"申请号重复：{items[0]['aid']} 出现 {len(items)} 次（第 {rows} 行）",
                             "fix": "一件申请一个号；重复的多半是复制行没改号，或者同一件记了两遍"})
            risk("✘", items[0]["applicant"], "申请号重复", items[0]["aid"],
                 f"申请号 {items[0]['aid']} 出现 {len(items)} 次（第 {rows} 行）", len(items))

    for r in recs:
        who = r["applicant"]
        if r["date"] is None:
            risk("✘", who, "申请日认不出", r["aid"] or f"第{r['row']}行",
                 f"第 {r['row']} 行申请日「{r['raw_date'] or '空'}」认不出，排不进窗口", 1)
        if not r["field"]:
            risk("⚠", who, "技术领域为空", r["aid"] or f"第{r['row']}行",
                 f"第 {r['row']} 行技术领域空着，跨领域判断会漏掉这一件", 1)
        if 0 < len(r["inventors"]) < 2:
            risk("⚠", who, "发明人过少", r["aid"] or f"第{r['row']}行",
                 f"第 {r['row']} 行只有 {len(r['inventors'])} 位发明人（{'、'.join(r['inventors'])}），"
                 f"一件申请至少 2 位", 1)

    # ---- 按申请人 ----
    groups_by_app = {}
    for r in recs:
        groups_by_app.setdefault(norm(r["applicant"]) or "（未填申请人）", []).append(r)

    info = {}
    all_groups = []
    for key, items in groups_by_app.items():
        who = items[0]["applicant"] or "（未填申请人）"
        alive = sorted([x for x in items if x["date"]], key=lambda x: (x["date"], x["row"]))
        row_info = {
            "name": who, "n": len(items), "valid": len(alive),
            "max30": 0, "max90": 0, "fields30": 0, "rep": None,
            "agencies": {}, "top_agency": None, "top_share": 0.0,
            "groups": 0, "short_inv": sum(1 for x in items if 0 < len(x["inventors"]) < 2),
            "risk": 0, "first": alive[0]["date"] if alive else None,
            "last": alive[-1]["date"] if alive else None,
        }

        # 30 天窗口
        if alive:
            c, i, j = best_window(alive, opt["window_days"], lambda seg: len(seg))
            row_info["max30"] = c
            if c > opt["max_per_window"]:
                seg = alive[i:j]
                risk("⚠", who, "30 天超量", refs_text(seg),
                     f"{fmt_d(seg[0]['date'])}～{fmt_d(seg[-1]['date'])} 这 {opt['window_days']} 天里"
                     f"申请 {c} 件，超过阈值 {opt['max_per_window']} 件", c)
        # 90 天窗口
        if alive:
            c9, i9, j9 = best_window(alive, 90, lambda seg: len(seg))
            row_info["max90"] = c9
            if c9 > opt["max_per_90"]:
                seg = alive[i9:j9]
                risk("⚠", who, "90 天超量", refs_text(seg),
                     f"{fmt_d(seg[0]['date'])}～{fmt_d(seg[-1]['date'])} 这 90 天里"
                     f"申请 {c9} 件，超过阈值 {opt['max_per_90']} 件", c9)
        # 同批跨领域
        if alive:
            def nfields(seg):
                return len({norm(x["field"]) for x in seg if x["field"]})
            k, i, j = best_window(alive, opt["window_days"], nfields)
            row_info["fields30"] = k
            if k and k > opt["max_fields"]:
                seg = alive[i:j]
                fs = []
                for x in seg:
                    fv = x["field"]
                    if fv and norm(fv) not in [norm(y) for y in fs]:
                        fs.append(fv)
                risk("⚠", who, "跨领域", refs_text(seg),
                     f"{fmt_d(seg[0]['date'])}～{fmt_d(seg[-1]['date'])} 同批 {len(seg)} 件涉及 "
                     f"{k} 个技术领域（阈值 {opt['max_fields']}）：{'、'.join(fs[:6])}", len(seg))
        # 同批发明人整批重复
        if alive:
            def rep(seg):
                if len(seg) < MIN_REPEAT_BATCH:
                    return 0.0
                cnt = {}
                for x in seg:
                    kk = tuple(sorted(x["inventors"]))
                    if kk:
                        cnt[kk] = cnt.get(kk, 0) + 1
                return (max(cnt.values()) / len(seg)) if cnt else 0.0
            v, i, j = best_window(alive, opt["window_days"], rep)
            seg = alive[i:j]
            if v and v > 0.8 and len(seg) >= MIN_REPEAT_BATCH:
                cnt = {}
                for x in seg:
                    kk = tuple(sorted(x["inventors"]))
                    if kk:
                        cnt[kk] = cnt.get(kk, 0) + 1
                top, c = max(cnt.items(), key=lambda kv: kv[1])
                row_info["rep"] = v
                risk("⚠", who, "发明人重复", refs_text(seg),
                     f"同批 {len(seg)} 件里 {c} 件的发明人完全相同（{v * 100:.1f}%，阈值 80%）："
                     f"{'、'.join(top)}", c)
        # 代理机构集中
        ag = {}
        for x in items:
            if x["agency"]:
                ag.setdefault(norm(x["agency"]), []).append(x)
        row_info["agencies"] = ag
        if ag and len(items) >= MIN_AGENCY_BATCH:
            top_key, top_items = max(ag.items(), key=lambda kv: len(kv[1]))
            share = len(top_items) / len(items)
            row_info["top_agency"] = top_items[0]["agency"]
            row_info["top_share"] = share
            if share > opt["max_agency_share"]:
                risk("⚠", who, "代理集中", refs_text(top_items),
                     f"{len(items)} 件里 {len(top_items)} 件由「{top_items[0]['agency']}」代理"
                     f"（{share * 100:.1f}%，阈值 {opt['max_agency_share'] * 100:.0f}%）", len(top_items))
        # 名称雷同
        gro = name_groups(items, opt["sim"])
        row_info["groups"] = len(gro)
        for g in gro:
            seg = g["members"]
            how = "去掉括号、序号、数字后完全相同" if g["same"] else \
                  f"去掉括号、序号、数字后相似度 ≥ {opt['sim'] * 100:.0f}%（最低 {g['sim'] * 100:.1f}%）"
            risk("⚠", who, "名称雷同", refs_text(seg),
                 f"{len(seg)} 件{how}：「{g['key']}」", len(seg))
            all_groups.append({"who": who, "group": g})
        info[key] = row_info

    for k, v in info.items():
        v["risk"] = sum(1 for r in risks if r["who"] == v["name"])

    order = {"✘": 0, "⚠": 1}
    risks.sort(key=lambda p: (order.get(p["lv"], 9), p["who"], p["type"]))
    problems.sort(key=lambda p: ({"✘": 0, "⚠": 1, "·": 2}[p["lv"]], p["row"] or 0))

    dates = sorted(r["date"] for r in recs if r["date"])
    agencies = {norm(r["agency"]) for r in recs if r["agency"]}
    fields = {norm(r["field"]) for r in recs if r["field"]}
    status_count = {}
    for r in recs:
        k = r.get("status_canon") or "未填/认不出"
        status_count[k] = status_count.get(k, 0) + 1

    counts = {}
    for r in risks:
        counts[r["type"]] = counts.get(r["type"], 0) + 1

    return {
        "recs": recs, "problems": problems, "risks": risks, "by_app": info,
        "groups": all_groups, "total": len(recs), "applicants": len(info),
        "agencies": len(agencies), "fields": len(fields),
        "d0": dates[0] if dates else None, "d1": dates[-1] if dates else None,
        "status_count": status_count, "counts": counts,
        "n_risk_app": len({r["who"] for r in risks}),
    }


RISK_TYPES = ("30 天超量", "90 天超量", "名称雷同", "跨领域", "发明人过少", "发明人重复",
              "代理集中", "申请号重复", "申请日认不出", "技术领域为空", "状态不在枚举")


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


def print_summary(res):
    print(f"申请 {res['total']} 件，申请人 {res['applicants']} 个，代理机构 {res['agencies']} 家，"
          f"技术领域 {res['fields']} 个；申请日 "
          + (f"{fmt_d(res['d0'])} ～ {fmt_d(res['d1'])}" if res["d0"] else "全都认不出"))
    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")

    print("\n一、有的风险类型（按条数）")
    rows = []
    for t in RISK_TYPES:
        n = res["counts"].get(t, 0)
        if n:
            rows.append([t, n])
    if rows:
        print_table(["风险类型", "条数"], rows)
    else:
        print("  没有触发任何风险规则。")

    print(f"\n二、涉及风险条款：{len(res['risks'])} 条，涉及 {res['n_risk_app']} 个申请人")
    for r in res["risks"][:10]:
        print(f"  {r['lv']} 【{r['type']}】{r['who']}　{r['basis']}")
    if len(res["risks"]) > 10:
        print(f"  （还有 {len(res['risks']) - 10} 条，见「风险清单」）")

    print("\n三、名称雷同组")
    if res["groups"]:
        rows = []
        for i, g in enumerate(res["groups"][:8], 1):
            seg = g["group"]["members"]
            rows.append([f"第 {i} 组", g["who"], len(seg), g["group"]["key"][:18],
                         "完全相同" if g["group"]["same"] else f"{g['group']['sim'] * 100:.0f}%"])
        print_table(["组", "申请人", "件数", "骨架", "相似度"], rows)
        if len(res["groups"]) > 8:
            print(f"  （还有 {len(res['groups']) - 8} 组，见「汇总」里的名称雷同组）")
    else:
        print("  没有名称雷同的组。")

    print("\n四、按申请人（申请量最多的 8 个）")
    rows = []
    for v in sorted(res["by_app"].values(), key=lambda x: (-x["n"], x["name"]))[:8]:
        rows.append([v["name"][:16], v["n"], v["max30"], v["max90"], v["fields30"],
                     f"{v['top_share'] * 100:.0f}%" if v["top_agency"] else "—", v["risk"]])
    if rows:
        print_table(["申请人", "件数", "30 天最多", "90 天最多", "同批领域", "最大代理", "风险"], rows)

    print("\n五、状态分布")
    rows = [[k, v] for k, v in sorted(res["status_count"].items(), key=lambda kv: (-kv[1], kv[0]))]
    if rows:
        print_table(["状态", "件数"], rows)

    if res["problems"]:
        print("\n六、数据问题（前 8 条）")
        for p in res["problems"][:8]:
            print(f"  {p['lv']} 第 {p['row']} 行　{p['what']}")
        if len(res["problems"]) > 8:
            print(f"  （还有 {len(res['problems']) - 8} 条，见「风险清单」和数据问题表）")


# ---------- Excel ----------

def _frames():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "box": Border(left=Side(style="thin", color="B0B0B0"),
                      right=Side(style="thin", color="B0B0B0"),
                      top=Side(style="thin", color="B0B0B0"),
                      bottom=Side(style="thin", color="B0B0B0")),
        "center": Alignment(horizontal="center", vertical="center"),
        "wrap": Alignment(vertical="top", wrap_text=True),
        "Font": Font,
    }


def _head(ws, row, head, fr):
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = fr["Font"](bold=True)
        c.fill = fr["head"]
        c.alignment = fr["center"]
        c.border = fr["box"]


def build_risks(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    fr = _frames()
    wb = Workbook()
    ws = wb.active
    ws.title = "风险清单"
    head = ["序号", "级别", "申请人", "风险类型", "涉及申请", "依据", "涉及件数"]
    ws.append([f"非正常专利申请自查 · 风险清单（共 {len(res['risks'])} 条）"])
    ws["A1"].font = fr["Font"](bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, fr)
    for i, r in enumerate(res["risks"], 1):
        ws.append([i, r["lv"], r["who"], r["type"], r["refs"], r["basis"], r["n"]])
        fill = fr["red"] if r["lv"] == "✘" else fr["yellow"]
        for j in range(1, len(head) + 1):
            c = ws.cell(i + 3, j)
            c.border = fr["box"]
            c.alignment = fr["wrap"]
            c.fill = fill
    for j, w in enumerate([6, 6, 26, 12, 34, 62, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "D4"

    ws2 = wb.create_sheet("数据问题")
    head2 = ["级别", "行号", "问题", "怎么改"]
    ws2.append(head2)
    _head(ws2, 1, head2, fr)
    for i, p in enumerate(res["problems"], 2):
        ws2.append([p["lv"], p["row"], p["what"], p["fix"]])
        fill = fr["red"] if p["lv"] == "✘" else (fr["yellow"] if p["lv"] == "⚠" else None)
        for j in range(1, 5):
            c = ws2.cell(i, j)
            c.border = fr["box"]
            c.alignment = fr["wrap"]
            if fill:
                c.fill = fill
    for j, w in enumerate([6, 7, 52, 56], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("按申请人")
    head3 = ["申请人", "申请件数", "风险条数", "30 天最多", "90 天最多", "同批领域", "名称雷同组"]
    ws3.append(head3)
    _head(ws3, 1, head3, fr)
    for i, v in enumerate(sorted(res["by_app"].values(), key=lambda x: (-x["risk"], -x["n"], x["name"])), 2):
        ws3.append([v["name"], v["n"], v["risk"], v["max30"], v["max90"], v["fields30"], v["groups"]])
        for j in range(1, len(head3) + 1):
            ws3.cell(i, j).border = fr["box"]
    for j, w in enumerate([26, 10, 10, 10, 10, 10, 12], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return out


def build_by_applicant(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    fr = _frames()
    wb = Workbook()
    ws = wb.active
    ws.title = "按申请人"
    head = ["申请人", "申请件数", "30 天最多", "90 天最多", "名称雷同组", "同批最多领域",
            "发明人不足 2 件", "同批发明人重复度", "代理机构数", "最大代理占比", "最大代理机构",
            "风险条数", "首次申请", "末次申请"]
    ws.append(head)
    _head(ws, 1, head, fr)
    for i, v in enumerate(sorted(res["by_app"].values(), key=lambda x: (-x["n"], x["name"])), 2):
        ws.append([v["name"], v["n"], v["max30"], v["max90"], v["groups"], v["fields30"],
                   v["short_inv"], (round(v["rep"] * 100, 1) if v["rep"] is not None else None),
                   len(v["agencies"]), round(v["top_share"] * 100, 1), v["top_agency"] or "",
                   v["risk"], fmt_d(v["first"]), fmt_d(v["last"])])
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = fr["box"]
            if j in (8, 10):
                ws.cell(i, j).number_format = '0.0"%"'
    tr = len(res["by_app"]) + 2
    ws.cell(tr, 1, "合计").font = fr["Font"](bold=True)
    ws.cell(tr, 2, res["total"]).font = fr["Font"](bold=True)
    ws.cell(tr, 5, len(res["groups"])).font = fr["Font"](bold=True)
    ws.cell(tr, 12, len(res["risks"])).font = fr["Font"](bold=True)
    for j in range(1, len(head) + 1):
        ws.cell(tr, j).fill = fr["green"]
        ws.cell(tr, j).border = fr["box"]
    for j, w in enumerate([26, 10, 10, 10, 10, 11, 12, 14, 10, 12, 24, 9, 12, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "B2"

    ws2 = wb.create_sheet("按代理机构")
    head2 = ["代理机构", "申请件数", "占全部", "涉及申请人", "申请人举例"]
    ws2.append(head2)
    _head(ws2, 1, head2, fr)
    ag = {}
    for r in res["recs"]:
        if r["agency"]:
            ag.setdefault(norm(r["agency"]), []).append(r)
    total = res["total"] or 1
    for i, items in enumerate(sorted(ag.values(), key=lambda x: (-len(x), x[0]["agency"])), 2):
        apps = []
        for x in items:
            if x["applicant"] and x["applicant"] not in apps:
                apps.append(x["applicant"])
        ws2.append([items[0]["agency"], len(items), round(len(items) / total * 100, 1),
                    len(apps), "、".join(apps[:5])])
        for j in range(1, 6):
            ws2.cell(i, j).border = fr["box"]
        ws2.cell(i, 3).number_format = '0.0"%"'
    for j, w in enumerate([26, 10, 10, 10, 46], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("按技术领域")
    head3 = ["技术领域", "申请件数", "占全部", "申请人数量"]
    ws3.append(head3)
    _head(ws3, 1, head3, fr)
    fd = {}
    for r in res["recs"]:
        if r["field"]:
            fd.setdefault(norm(r["field"]), []).append(r)
    for i, items in enumerate(sorted(fd.values(), key=lambda x: (-len(x), x[0]["field"])), 2):
        ws3.append([items[0]["field"], len(items), round(len(items) / total * 100, 1),
                    len({norm(x["applicant"]) for x in items})])
        for j in range(1, 5):
            ws3.cell(i, j).border = fr["box"]
        ws3.cell(i, 3).number_format = '0.0"%"'
    for j, w in enumerate([24, 10, 10, 12], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return out


def build_overview(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    fr = _frames()
    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    head = ["项目", "数值", "说明"]
    ws.append(head)
    _head(ws, 1, head, fr)
    overview = [
        ("申请件数", res["total"], "清单里一行一件"),
        ("申请人", res["applicants"], "按申请人名称归并（全半角、空格不影响）"),
        ("代理机构", res["agencies"], "没写代理机构的不算"),
        ("技术领域", res["fields"], "按表里的技术领域列去重"),
        ("最早申请日", fmt_d(res["d0"]), "申请日认不出的不参与"),
        ("最晚申请日", fmt_d(res["d1"]), ""),
        ("风险条数", len(res["risks"]), "✘ 必须处理 + ⚠ 要留意"),
        ("涉及申请人", res["n_risk_app"], "至少有一条风险的申请人"),
        ("数据问题", len(res["problems"]), "申请号重复、日期认不出、领域空、状态不认识等"),
        ("名称雷同组", len(res["groups"]), "同一申请人内相似度达阈值的成组"),
        ("30 天超量", res["counts"].get("30 天超量", 0), f"窗口 {meta['window_days']} 天，"
                                                      f"阈值 {meta['max_per_window']} 件"),
        ("90 天超量", res["counts"].get("90 天超量", 0), f"阈值 {meta['max_per_90']} 件"),
        ("跨领域", res["counts"].get("跨领域", 0), f"同批超过 {meta['max_fields']} 个技术领域"),
        ("代理集中", res["counts"].get("代理集中", 0), f"一家占比超过 {meta['max_agency_share'] * 100:.0f}%"),
    ]
    for i, (k, v, note) in enumerate(overview, 2):
        ws.cell(i, 1, k).border = fr["box"]
        ws.cell(i, 2, v).border = fr["box"]
        ws.cell(i, 3, note).border = fr["box"]
        if k in ("申请件数", "风险条数"):
            ws.cell(i, 1).font = fr["Font"](bold=True)
    for j, w in enumerate([16, 14, 46], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("风险类型")
    head2 = ["风险类型", "条数", "级别", "说明"]
    ws2.append(head2)
    _head(ws2, 1, head2, fr)
    desc = {
        "30 天超量": "同一申请人在一个 30 天窗口里的申请量超过阈值，先自查是不是凑数申报",
        "90 天超量": "拉长到 90 天仍然超量，说明是持续批量申报",
        "名称雷同": "发明名称去掉括号、序号、数字后相同或高度相似，成组列在「名称雷同组」",
        "跨领域": "同一批申请横跨过多技术领域，和申请人的实际业务对不上要说明",
        "发明人过少": "一件申请只有 1 位发明人",
        "发明人重复": "同一批里绝大多数申请的发明人完全相同",
        "代理集中": "同一申请人的申请几乎都由一家代理机构递交",
        "申请号重复": "同一个申请号出现两次以上",
        "申请日认不出": "申请日空着或格式认不出，排不进窗口",
        "技术领域为空": "技术领域没填，跨领域判断会漏",
        "状态不在枚举": "状态写法不在常见枚举里",
    }
    for i, t in enumerate(RISK_TYPES, 2):
        lv = "✘" if t in ("申请号重复", "申请日认不出") else "⚠"
        ws2.append([t, res["counts"].get(t, 0), lv, desc.get(t, "")])
        for j in range(1, 5):
            ws2.cell(i, j).border = fr["box"]
            ws2.cell(i, j).alignment = fr["wrap"]
            if res["counts"].get(t, 0):
                ws2.cell(i, j).fill = fr["red"] if lv == "✘" else fr["yellow"]
    for j, w in enumerate([16, 8, 6, 66], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("名称雷同组")
    head3 = ["组号", "申请人", "件数", "骨架", "相似度", "涉及申请", "涉及名称"]
    ws3.append(head3)
    _head(ws3, 1, head3, fr)
    for i, g in enumerate(res["groups"], 2):
        seg = g["group"]["members"]
        ws3.append([i - 1, g["who"], len(seg), g["group"]["key"],
                    "完全相同" if g["group"]["same"] else f"{g['group']['sim'] * 100:.1f}%",
                    refs_text(seg, 10), "；".join(x["title"] for x in seg[:6])])
        for j in range(1, 8):
            ws3.cell(i, j).border = fr["box"]
            ws3.cell(i, j).alignment = fr["wrap"]
    for j, w in enumerate([6, 24, 7, 26, 10, 40, 60], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    ws4 = wb.create_sheet("口径说明")
    ws4["A1"] = "这份自查怎么算的"
    ws4["A1"].font = fr["Font"](bold=True, size=12)
    notes = [
        ("数据来源", meta["note"]),
        ("申请量窗口", f"从某件申请那天起算 {meta['window_days']} 个自然日（含当天）；"
                     f"超过 {meta['max_per_window']} 件报 30 天超量，90 天窗口超过 {meta['max_per_90']} 件报 90 天超量"),
        ("名称雷同", f"发明名称去掉括号里的内容、数字、空格、标点后比：骨架相同，或相似度 ≥ "
                  f"{meta['sim'] * 100:.0f}% 的合成一组；只在同一申请人内部比"),
        ("跨领域", f"同一申请人的申请按 {meta['window_days']} 天滑动窗口分批，一批里不同技术领域超过 "
                f"{meta['max_fields']} 个就报"),
        ("发明人", f"一件申请少于 2 位发明人报「过少」；同批 {MIN_REPEAT_BATCH} 件以上、"
                f"发明人组合完全相同的比例超过 80% 报「重复」"),
        ("代理集中", f"申请人有 {MIN_AGENCY_BATCH} 件以上时才算，一家代理机构占比超过 "
                  f"{meta['max_agency_share'] * 100:.0f}% 报"),
        ("状态", "受理 / 公开 / 实审 / 授权 / 驳回 / 撤回 / 放弃 / 无效 / 终止 / 复审 / 分案，"
               "认不出的写法报出来让你改"),
        ("口径", "只按清单里的记录算；是不是非正常申请由审查部门认定，这份清单是自查和说明用的底稿"),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws4.cell(i, 1, k).font = fr["Font"](bold=True)
        ws4.cell(i, 2, v)
        ws4.cell(i, 1).border = fr["box"]
        ws4.cell(i, 2).border = fr["box"]
        ws4.cell(i, 2).alignment = fr["wrap"]
    ws4.column_dimensions["A"].width = 14
    ws4.column_dimensions["B"].width = 88

    wb.save(str(out))
    return out


# ---------- 命令 ----------

def load_book(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, a.sheet)
    if a.sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rows in sheets:
            _, _, sc = find_app_header(rows)
            if sc > best[0]:
                best = (sc, (nm, rows))
        if best[0] < 0:
            raise hk.UserError("没找到申请清单：表头里要有「申请人」「申请日」两列")
        name, rows = best[1]
    hrow, cols, sc = find_app_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到申请表头：需要「申请人」「申请日」，"
                           "表头放在前几行，别合并单元格")
    return f, name, rows, hrow, cols


def _options(a):
    def num(name, v, lo, hi):
        try:
            x = float(v)
        except (TypeError, ValueError):
            raise hk.UserError(f"{name} 要写数字：{v}")
        if not (lo <= x <= hi):
            raise hk.UserError(f"{name} 要在 {lo}～{hi} 之间：{v}")
        return x

    win = int(num("--window-days", a.window_days, 1, 730))
    mpw = int(num("--max-per-window", a.max_per_window, 1, 10000))
    m90 = int(num("--max-per-90", a.max_per_90, 1, 100000))
    sim = num("--sim", a.sim, 0.5, 1.0)
    mf = int(num("--max-fields", a.max_fields, 1, 100))
    share = num("--max-agency-share", a.max_agency_share, 0.1, 1.0)
    return {"window_days": win, "max_per_window": mpw, "max_per_90": m90,
            "sim": sim, "max_fields": mf, "max_agency_share": share}


def run_audit(a):
    opt = _options(a)
    f, sheet, rows, hrow, cols = load_book(a)
    recs = parse_apps(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"「{sheet}」里只有表头，没有申请记录；先跑 sample 看看表该怎么填")
    res = analyze(recs, opt)
    return res, f, sheet, cols, opt


def cmd_audit(a):
    res, f, sheet, cols, opt = run_audit(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls1 = hk.new_path(out_dir / "风险清单.xlsx")
    xls2 = hk.new_path(out_dir / "按申请人汇总.xlsx")
    xls3 = hk.new_path(out_dir / "汇总.xlsx")
    meta = {
        "window_days": opt["window_days"], "max_per_window": opt["max_per_window"],
        "max_per_90": opt["max_per_90"], "sim": opt["sim"], "max_fields": opt["max_fields"],
        "max_agency_share": opt["max_agency_share"],
        "note": (f"数据来源：{f.name}（工作表「{sheet}」）；窗口 {opt['window_days']} 天、"
                 f"阈值 {opt['max_per_window']} 件 / 90 天 {opt['max_per_90']} 件、"
                 f"名称相似度 {opt['sim']:.0%}、同批领域上限 {opt['max_fields']} 个、"
                 f"代理占比上限 {opt['max_agency_share']:.0%}。"),
    }
    build_risks(xls1, res, meta)
    build_by_applicant(xls2, res, meta)
    build_overview(xls3, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(APP_NAME[r] for r in APP_ORDER if r in cols))
    print_summary(res)
    print("\n已生成：")
    print(f"  {xls1}")
    print("    风险清单（申请人、风险类型、涉及申请、依据）+ 数据问题 + 按申请人")
    print(f"  {xls2}")
    print("    按申请人 + 按代理机构 + 按技术领域")
    print(f"  {xls3}")
    print("    总览 + 风险类型 + 名称雷同组 + 口径说明")
    print("\n改过清单之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    """不带文件：内置小例子自检；带文件：只检查不出文件"""
    if not a.file:
        return selftest()
    res, f, sheet, cols, opt = run_audit(a)
    print(f"检查：{f.name}（工作表「{sheet}」，{res['total']} 件）——只检查，不写文件")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(APP_NAME[r] for r in APP_ORDER if r in cols))
    print_summary(res)
    print("\n要出三个 Excel 跑：audit " + f.name)
    if a.strict and any(r["lv"] == "✘" for r in res["risks"]):
        return 1
    return 0


def selftest():
    print("内置例子自检（非正常专利申请自查）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def R(row, aid, applicant, off, title, field, agency="甲代理", inventors="张三、李四",
          status="实审", today=date(2026, 3, 1)):
        return {"row": row, "aid": aid, "applicant": applicant,
                "date": today - timedelta(days=off), "raw_date": str(off),
                "title": title, "field": field, "agency": agency,
                "inventors": split_names(inventors), "raw_inventors": inventors,
                "status": status}

    OPT = {"window_days": 30, "max_per_window": 10, "max_per_90": 30,
           "sim": 0.9, "max_fields": 4, "max_agency_share": 0.8}

    print("\n例子 1：30 天里 11 件，超过 10 件")
    recs = [R(i + 2, f"CN{i + 1:09d}", "甲公司", i, f"一种{i}号夹具", "机械") for i in range(11)]
    r = analyze(recs, OPT)
    hit = [x for x in r["risks"] if x["type"] == "30 天超量"]
    ok(len(hit) == 1 and hit[0]["n"] == 11, f"11 件挤在 11 天里 → 报 1 条 30 天超量（实际 {len(hit)} 条）")
    r10 = analyze(recs[:10], OPT)
    ok(not [x for x in r10["risks"] if x["type"] == "30 天超量"], "10 件正好等于阈值，不报")

    print("\n例子 2：90 天里 31 件，超过 30 件")
    recs = [R(i + 2, f"CN{i + 1:09d}", "乙公司", i * 2, f"一种{i}号阀门", "机械",
              inventors=f"工{i % 3}、检{i % 3}") for i in range(31)]
    r = analyze(recs, OPT)
    hit = [x for x in r["risks"] if x["type"] == "90 天超量"]
    ok(len(hit) == 1 and hit[0]["n"] == 31, f"31 件分布在 90 天里 → 报 90 天超量（实际 {len(hit)} 条）")

    print("\n例子 3：名称去括号、序号、数字后雷同")
    recs = [
        R(2, "CN1", "丙公司", 1, "一种智能垃圾桶（方案一）", "智能家居"),
        R(3, "CN2", "丙公司", 2, "一种智能垃圾桶（方案二）", "智能家居"),
        R(4, "CN3", "丙公司", 3, "一种智能垃圾桶 2", "智能家居"),
        R(5, "CN4", "丙公司", 4, "一种扫地机器人", "智能家居"),
    ]
    r = analyze(recs, OPT)
    g = r["groups"]
    ok(len(g) == 1 and len(g[0]["group"]["members"]) == 3,
       f"3 个「一种智能垃圾桶」合成 1 组（实际 {len(g)} 组，{len(g[0]['group']['members']) if g else 0} 件）")
    ok(g and g[0]["group"]["same"] and g[0]["group"]["key"] == "一种智能垃圾桶",
       "骨架 = 一种智能垃圾桶，判定为完全相同")

    print("\n例子 4：同批跨 5 个技术领域（阈值 4）")
    recs = [R(i + 2, f"CN{i + 1}", "丁公司", i, f"一种{i}号装置", f"领域{i}")
            for i in range(5)]
    r = analyze(recs, OPT)
    hit = [x for x in r["risks"] if x["type"] == "跨领域"]
    ok(len(hit) == 1 and "5 个技术领域" in hit[0]["basis"], "5 个领域 → 报跨领域")

    print("\n例子 5：发明人过少、整批重复")
    recs = [R(i + 2, f"CN{i + 1}", "戊公司", i, f"一种{i}号结构", "机械", inventors="王五")
            for i in range(3)]
    r = analyze(recs, OPT)
    short = [x for x in r["risks"] if x["type"] == "发明人过少"]
    ok(len(short) == 3, f"3 件都只有 1 位发明人 → 3 条过少（实际 {len(short)}）")
    rep = [x for x in r["risks"] if x["type"] == "发明人重复"]
    ok(len(rep) == 1 and rep[0]["n"] == 3, f"3 件发明人全同 → 1 条重复（实际 {len(rep)}）")

    print("\n例子 6：代理集中 4 件全给一家")
    recs = [R(i + 2, f"CN{i + 1}", "己公司", i * 5, f"一种{i}号涂层", f"材料{i % 2}",
              inventors=f"甲{i}、乙{i}") for i in range(4)]
    r = analyze(recs, OPT)
    hit = [x for x in r["risks"] if x["type"] == "代理集中"]
    ok(len(hit) == 1 and hit[0]["n"] == 4, "4 件全由甲代理 → 报代理集中（100% > 80%）")

    print("\n例子 7：申请号重复、日期认不出、领域为空、状态不认识")
    recs = [
        R(2, "CN202610000001", "庚公司", 1, "一种水表", "仪器仪表", inventors="顾明、李静"),
        R(3, "CN202610000001", "庚公司", 2, "一种水表终端", "仪器仪表", inventors="顾明、李静"),
        R(4, "CN202610000003", "庚公司", 3, "一种阀门", "", inventors="顾明", status="转让登记"),
    ]
    recs[2]["date"], recs[2]["raw_date"] = None, "待定"
    r = analyze(recs, OPT)
    ok(any(x["type"] == "申请号重复" for x in r["risks"]), "同一申请号两次 → 报申请号重复")
    ok(any(x["type"] == "申请日认不出" for x in r["risks"]), "申请日「待定」→ 报日期认不出")
    ok(any(x["type"] == "技术领域为空" for x in r["risks"]), "领域空 → 报技术领域为空")
    ok(any(p["lv"] == "⚠" and "状态不在枚举" in p["what"] for p in r["problems"]),
       "状态「转让登记」→ 报状态不在枚举")

    print("\n例子 8：窗口和阈值可以改")
    recs = [R(i + 2, f"CN{i + 1}", "辛公司", i * 20, f"一种{i}号工装", "机械",
              inventors=f"人{i}") for i in range(6)]
    r = analyze(recs, dict(OPT, window_days=100, max_per_window=10))
    ok(not [x for x in r["risks"] if x["type"] == "30 天超量"],
       "6 件摊在 100 天里，30 天窗口最多 2 件，不报")
    r = analyze(recs, dict(OPT, window_days=200, max_per_window=5))
    ok(bool([x for x in r["risks"] if x["type"] == "30 天超量"]), "--window-days 200 --max-per-window 5 时报超量")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：30 天 / 90 天窗口计数、名称雷同分组、跨领域、发明人过少和重复、"
          "代理集中、申请号重复、日期认不出、领域为空、状态枚举都对。")
    return 0


HY_PARTS = ["高精度", "自动化", "组合式", "可调节", "防松", "轻量化"]
HY_OBJS = ["液压夹具", "齿轮箱", "传动轴", "冲压模具", "装配工装", "输送机构"]
HX_FIELDS = ["智能家居", "物联网", "机械结构", "电子电路", "通信技术"]


def sample_rows(today):
    rows = []

    # 华信：12 件挤在 12 天里，8 件名称雷同，横跨 5 个领域，全部一家代理
    hx_titles = [f"一种智能垃圾桶（方案{i}）" for i in
                 ("一", "二", "三", "四", "五", "六", "七", "八")]
    hx_titles += ["智能垃圾分类箱（实施例1）", "一种智能垃圾桶盖", "智能环卫调度系统",
                  "垃圾投放口自动开合装置"]
    for i, t in enumerate(hx_titles):
        inv = "张伟、李娜"
        if i == 10:
            inv = "王强"
        elif i == 11:
            inv = "张伟、李娜、赵敏"
        rows.append((f"CN20261000{1001 + i}", "华信智能科技（深圳）有限公司",
                     today - timedelta(days=i + 1), t, HX_FIELDS[i % 5],
                     "信达专利代理事务所（普通合伙）", inv, "实审" if i % 3 else "已受理"))

    # 恒远：31 件摊在 90 天里，两家代理轮着来，发明人轮换
    for i in range(31):
        title = f"一种{HY_PARTS[i % 6]}{HY_OBJS[(i // 6) % 6]}"
        inv = ("王建国、刘海涛", "王建国、陈立", "刘海涛、陈立")[i % 3]
        rows.append((f"CN20262000{2001 + i}", "恒远机械制造有限公司",
                     today - timedelta(days=92 - (i * 88) // 30), title,
                     "机械加工" if i % 2 else "液压传动",
                     "中正知识产权代理有限公司" if i % 2 else "恒久专利代理事务所",
                     inv, ("实审", "已公开", "已受理")[i % 3]))

    # 星辰：4 件，1 件只有 1 位发明人，代理 3/4
    xc = [
        ("一种基于区块链的电子合同存证方法", "软件与信息服务", "云启知识产权代理", "陈晨"),
        ("电子签章验签方法", "软件与信息服务", "云启知识产权代理", "陈晨、周琳"),
        ("合同要素抽取方法", "人工智能", "启明专利代理", "周琳、吴迪"),
        ("一种电子合同归档系统", "软件与信息服务", "云启知识产权代理", "陈晨、吴迪、郑楠"),
    ]
    for i, (t, fd, ag, inv) in enumerate(xc):
        rows.append((f"CN20263000{3001 + i}", "星辰网络科技有限公司",
                     today - timedelta(days=150 - i * 35), t, fd, ag, inv,
                     ("实审", "已公开", "已授权", "已受理")[i]))

    # 蓝海：4 件全给一家代理
    lh = ["一种耐高温防腐涂层", "水性环氧树脂涂料", "一种涂层固化工艺", "防腐涂层附着力检测方法"]
    for i, t in enumerate(lh):
        rows.append((f"CN20264000{4001 + i}", "蓝海新材料有限公司",
                     today - timedelta(days=60 - i * 10), t, "新材料",
                     "蓝海专利代理事务所", ("孙磊、马宁", "孙磊、马宁", "孙磊、马宁、钱进",
                                         "马宁")[i], ("已授权", "实审", "已公开", "已受理")[i]))

    # 顾先：故意留数据问题
    rows.append(("CN202650005001", "顾先仪表有限公司", today - timedelta(days=30),
                 "一种智能水表远程抄表方法", "仪器仪表", "恒通专利代理事务所", "顾明、李静", "实审"))
    rows.append(("CN202650005001", "顾先仪表有限公司", today - timedelta(days=28),
                 "一种智能水表抄表终端", "仪器仪表", "恒通专利代理事务所", "顾明、李静", "已公开"))
    rows.append(("CN202650005003", "顾先仪表有限公司", "待定",
                 "一种水表阀门控制装置", "仪器仪表", "恒通专利代理事务所", "顾明", "已受理"))
    rows.append(("CN202650005004", "顾先仪表有限公司", today - timedelta(days=26),
                 "智能水表数据采集终端", "", "恒通专利代理事务所", "顾明、李静", "已受理"))
    rows.append(("CN202650005005", "顾先仪表有限公司", today - timedelta(days=25),
                 "一种水表防冻结构", "仪器仪表", "恒通专利代理事务所", "顾明、李静", "转让登记"))
    return rows


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = parse_date(a.today) or date.today()
    out = Path(a.out).expanduser() if a.out else Path.cwd() / "申请清单.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "申请清单.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "申请清单"
    ws["A1"] = "专利申请清单（示例，申请人、发明人、申请号都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["申请号", "申请人", "申请日", "发明名称", "技术领域", "代理机构", "发明人", "状态"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    rows = sample_rows(today)
    for i, r in enumerate(rows, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 3 and isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([18, 30, 12, 34, 16, 30, 22, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        f"{len(rows)} 件申请、5 个申请人。",
        "华信智能科技：12 件挤在 12 天里 → 30 天超量；8 件「一种智能垃圾桶（方案N）」→ 名称雷同；"
        "横跨 5 个技术领域 → 跨领域；12 件全部信达代理 → 代理集中；其中 10 件发明人都是张伟、李娜 → 发明人重复。",
        "恒远机械：31 件摊在 90 天里 → 90 天超量（30 天窗口里也有 11 件，所以 30 天超量也会报）。",
        "星辰网络：1 件只有陈晨 1 位发明人 → 发明人过少。",
        "蓝海新材料：4 件全部蓝海代理 → 代理集中；最后一件只有马宁 1 位发明人。",
        "顾先仪表：申请号 CN202650005001 出现两次 → 申请号重复；一件申请日写「待定」→ 日期认不出；"
        "一件技术领域空着；一件状态写「转让登记」→ 状态不在枚举。",
        "跑 audit 申请清单.xlsx 看风险清单；改 --max-per-window、--sim、--max-fields 能看出不同的阈值。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
        ws2.cell(i, 1).alignment = Alignment(wrap_text=True, vertical="top")
    ws2.column_dimensions["A"].width = 100

    wb.save(str(out))
    print(f"已存：{out}（申请清单 {len(rows)} 件 + 说明）")
    print("故意留的：30 天超量、90 天超量、名称雷同 1 组、跨领域、发明人过少、发明人重复、"
          "代理集中 2 个申请人、申请号重复、日期认不出、领域为空、状态不认识。")
    print("\n接着跑：audit 申请清单.xlsx　（默认 30 天 10 件、90 天 30 件）")
    print("　　　　check 申请清单.xlsx　（只看检查结果，不写文件）")
    print("　　　　check　（内置例子自检）")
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
        import difflib as _dl
        if _dl.SequenceMatcher(None, "一种智能垃圾桶", "一种智能垃圾桶").ratio() != 1.0:
            ok = False
            print("difflib 算得不对，Python 环境有问题")
    except Exception:  # noqa: BLE001
        ok = False
        print("标准库 difflib 用不了")
    print("只用 openpyxl 和标准库，不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="fcz.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def add_common(c):
        c.add_argument("--sheet", help="申请清单在 Excel 的第几张表")
        c.add_argument("--window-days", default=str(WINDOW_DAYS), help="密集申请窗口天数，默认 30")
        c.add_argument("--max-per-window", default=str(MAX_PER_WINDOW), help="窗口内超过几件算超量，默认 10")
        c.add_argument("--max-per-90", default=str(MAX_PER_90), help="90 天窗口超过几件算超量，默认 30")
        c.add_argument("--sim", default=str(SIM), help="名称相似度阈值，默认 0.9")
        c.add_argument("--max-fields", default=str(MAX_FIELDS), help="同批最多几个技术领域，默认 4")
        c.add_argument("--max-agency-share", default=str(MAX_AGENCY_SHARE),
                       help="一家代理机构最多占多少，默认 0.8")

    c = s.add_parser("audit", help="主命令：查申请清单，出风险清单、按申请人汇总、汇总")
    c.add_argument("file", help="申请清单 Excel（一行一件）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    add_common(c)

    c = s.add_parser("check", help="不带文件：内置例子自检；带文件：只检查不出文件")
    c.add_argument("file", nargs="?", help="申请清单 Excel（不写就跑内置自检）")
    c.add_argument("--strict", action="store_true", help="有 ✘ 风险时退出码 1")
    add_common(c)

    c = s.add_parser("sample", help="造示例：申请清单.xlsx（56 件，含各类风险）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="示例日期按哪天往前排（默认今天）")
    return hk.run(p, {"audit": cmd_audit, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
