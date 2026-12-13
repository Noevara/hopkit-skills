"""采购需求解析：读采购需求条目表（序号、类别 资格/技术/商务/交付/服务、条款、是否星号、
是否加分项、证明材料、备注），按类别汇总条数和星号条数，把星号条款和加分项单独成表，
逐条检查资格条件有没有对应证明材料、常见资格有没有漏，标技术条款里的模糊表述和指定品牌/
型号/产地/专利等排他性表述，核对商务和交付条款有没有付款方式、质保期、交付期、验收标准、
违约责任、投标有效期。出需求解析表、风险清单、响应材料清单三个 Excel。
只解析用户给的表，不联网、不查招标公告、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("按你给的需求表逐条解析：条款原文、星号标记、证明材料以招标文件和采购人的书面澄清为准；"
            "本技能只看表里的字，不判断条款是否合法合规，也不替你决定投不投、报多少。")
UNCLASSIFIED = "未分类"

CATS = ["资格", "技术", "商务", "交付", "服务"]

# ---------- 表头 ----------

ALIASES = {
    "seq": ("序号", "编号", "条款序号", "行号", "条款编号", "序", "项次"),
    "cat": ("类别", "分类", "条款类别", "类型", "评审类别", "需求类别", "条款分类", "需求分类"),
    "text": ("条款", "条款内容", "要求", "需求内容", "招标要求", "采购需求", "条款要求",
             "技术参数", "技术指标", "需求条款", "实质性条款", "内容", "参数"),
    "star": ("是否星号", "星号", "星号条款", "是否带星", "带星号", "是否★", "★", "实质性要求"),
    "plus": ("是否加分项", "加分项", "是否加分", "加分", "加分条款", "评分项"),
    "proof": ("证明材料", "证明文件", "证明材料要求", "需提供材料", "佐证材料", "提供材料", "材料要求"),
    "note": ("备注", "说明", "备注说明"),
}
ORDER = ["seq", "cat", "text", "star", "plus", "proof", "note"]
NAME = {"seq": "序号", "cat": "类别", "text": "条款", "star": "是否星号",
        "plus": "是否加分项", "proof": "证明材料", "note": "备注"}

CAT_ALIAS = {
    "资格": ("资格", "资格条件", "资格要求", "资格性", "资格性审查", "资质", "资质要求", "资格条款"),
    "技术": ("技术", "技术参数", "技术要求", "技术规格", "技术部分", "技术指标", "技术条款", "技术评审"),
    "商务": ("商务", "商务条款", "商务要求", "商务部分", "商务条件", "商务评审"),
    "交付": ("交付", "交货", "交付要求", "交货要求", "工期", "供货", "实施", "交付期", "交货期", "进度"),
    "服务": ("服务", "服务要求", "售后服务", "服务部分", "服务条款", "运维", "售后"),
}

YES = {"是", "星号", "是星号", "★", "星", "√", "✓", "对", "有", "必须", "强制", "y", "yes", "true", "1", "1.0"}
NO = {"否", "不是", "非星号", "无", "×", "✗", "错", "不需要", "不", "n", "no", "false", "0", "0.0",
      "-", "—", "/", "一般"}

# 模糊表述：命中就算，长词优先（"国内领先"命中后不再单报"领先"）
FUZZY = [
    ("国内领先", "改成可核查的行业水平或具体指标，例如「同类产品近三年市场占有率前五」或写清对标的国标/行标"),
    ("行业领先", "改成可核查的行业水平或具体指标，别用「领先」这种没法判定的说法"),
    ("安全可靠", "写清安全指标：防护等级、绝缘等级、安全认证（如 GB、IEC 标准号）"),
    ("性能优越", "写清性能指标和限值，例如「COP ≥ 3.2」「噪声 ≤ 65dB(A)」"),
    ("质量优良", "改成可判定的质量要求：「一次验收合格率 ≥ 98%」「质保期内故障率 ≤ 2%」"),
    ("满足使用", "写清满足什么：工况、负荷、环境条件、验收指标，否则评委没法打分"),
    ("满足需求", "写清满足哪些具体需求，逐项对应指标"),
    ("性价比高", "改成可比的指标：全生命周期成本、能耗、备件价格"),
    ("操作方便", "改成可量化的操作要求：操作步骤数、单人可完成时间、培训时长"),
    ("先进适用", "改成具体的先进性指标（效率、能耗、精度）和适用条件"),
    ("良好", "改成可核查的等级或指标，例如「外观无明显缺陷」「验收一次合格」"),
    ("先进", "写清「先进」怎么判：对比的国标/行标、效率或精度指标"),
    ("优质", "改成可验收的质量标准：合格率、故障率、检测报告"),
    ("高效", "写清效率指标：单位时间产出、能耗比、响应时间"),
    ("稳定", "写清稳定性指标：连续运行时长、故障间隔 MTBF、可用率"),
    ("合理", "改成具体数值或区间，例如「工期 ≤ 60 日历天」「布局满足 XX 规范」"),
    ("优良", "改成可判定的等级或检测结论"),
    ("优秀", "改成可判定的等级或检测结论"),
    ("可靠", "写清可靠性指标：MTBF、可用率、故障率"),
    ("完善", "写清包含哪些内容：章节、模块、响应时限、备件清单"),
    ("齐全", "列清要哪些材料/配件，逐项列名单"),
    ("充足", "写清数量：备件品种和数量、库存周转天数"),
    ("及时", "写清时限：X 小时内响应、X 小时内到场"),
    ("快速", "写清时限：X 小时内响应、X 个工作日内完成"),
    ("便捷", "写清操作要求：步骤数、耗时、是否需要专用工具"),
    ("舒适", "写清可测的舒适性指标：噪声、温度、风速、照度"),
    ("美观", "改成可验收的外观标准：色差、表面处理、无明显划痕"),
    ("领先", "改成可核查的行业水平或具体指标"),
    ("一流", "改成可核查的行业水平或具体指标"),
    ("卓越", "改成可核查的行业水平或具体指标"),
    ("耐用", "写清寿命指标：设计寿命、循环次数、耐磨等级"),
    ("灵活", "写清可扩展的规格：接口数量、扩展槽、兼容标准"),
    ("丰富", "列清功能清单，别用「丰富」"),
    ("强大", "列清功能清单和性能指标"),
    ("方便", "写清操作要求：步骤数、耗时、是否需要专用工具"),
]
FUZZY_WORDS = [w for w, _ in FUZZY]
FUZZY_FIX = dict(FUZZY)

# 排他性：先查具体（指定厂家、或同等档次），再查通用（品牌/型号、产地、专利、独家）
EXCL = [
    ("指定厂家/品牌", r"指定(?:品牌|型号|厂家|厂商|产地|供应商|产品)"),
    ("参考品牌", r"或同等|或相当于|同等档次|同等及以上|或优于"),
    ("品牌/型号", r"品牌|型号|商标"),
    ("产地/进口", r"原产地|产地要求|原装进口|须为进口|进口产品"),
    ("专利/专有技术", r"专利|专有技术"),
    ("独家/唯一", r"独家|唯一"),
]
MITIGATE = re.compile(r"或同等|或相当于|同等档次|同等及以上|或优于|或以上")

# 商务/交付条款必须有的六项
REQUIRED = [
    ("付款方式", ("付款方式", "付款条件", "结算方式", "支付方式", "付款进度", "预付款", "进度款", "支付比例"),
     "✘", "没有付款方式，报价和现金流都没法做；投标前必须问清预付款、进度款、质保金比例和支付节点"),
    ("质保期", ("质保期", "保修期", "质量保证期", "免费保修", "维保期", "质保年限", "保修年限"),
     "⚠", "没有质保期，质保成本估不出来；按行业惯例先按 12～24 个月估，再向采购人书面确认"),
    ("交付期", ("交付期", "交货期", "工期", "供货期", "交付时间", "交货时间", "交付日期",
                "完成供货", "天内完成", "日历天", "供货时间", "实施周期"),
     "✘", "没有交付期，排不出进度、算不出赶工成本；必须在澄清阶段问明"),
    ("验收标准", ("验收标准", "验收方式", "验收办法", "验收条件", "验收要求", "验收程序", "验收合格标准"),
     "✘", "没有验收标准，交付了也可能不给验收；写清验收内容、方法、判定指标和验收组织方式"),
    ("违约责任", ("违约责任", "违约金", "逾期交货", "逾期付款", "赔偿损失", "罚则", "延期赔偿"),
     "⚠", "没有违约责任，逾期和质量的罚则不明；问清日罚比例、上限和免责情形"),
    ("投标有效期", ("投标有效期", "报价有效期", "响应文件有效期", "投标文件有效期"),
     "⚠", "没有投标有效期，不知道报价要锁多久；一般 60～90 天，超长要算资金占用成本"),
]

# 常见资格条件
QUAL = [
    ("营业执照", ("营业执照", "法人证书", "事业单位法人证书", "统一社会信用代码"),
     "营业执照副本（加盖公章）"),
    ("资质证书", ("资质", "许可证", "认证证书", "等级证书"),
     "资质证书（对应等级，加盖公章）"),
    ("业绩", ("业绩", "案例", "类似项目", "同类项目", "合同业绩", "项目经验"),
     "同类项目合同关键页 + 验收证明"),
    ("财务报告", ("财务报告", "审计报告", "财务报表", "财务状况", "资产负债"),
     "近一年经审计的财务报告"),
    ("社保缴纳", ("社保", "社会保险", "养老保险", "缴纳证明", "参保"),
     "近三个月社保缴纳证明"),
    ("无重大违法记录", ("无重大违法", "重大违法记录", "失信被执行人", "信用中国", "严重违法失信", "信用记录"),
     "无重大违法记录书面声明 + 信用中国查询截图"),
]

GENERIC = [
    ("投标函（含投标有效期承诺）", "投标函通常还承载投标有效期，缺了直接废标"),
    ("法定代表人身份证明及授权委托书", "非法人本人签字的必须有授权书"),
    ("开标一览表 / 报价表", "报价口径要和需求条款对得上，含税、含运费、含安装要写清"),
    ("技术参数偏离表", "逐条写正偏离/负偏离/无偏离，星号条款必须逐条响应"),
    ("商务条款偏离表", "付款、质保、交付、违约逐条表态"),
    ("资格声明", "常见「无重大违法记录」「非失信被执行人」都靠这份声明"),
]

# ---------- 工具 ----------

def norm(h):
    s = str(h if h is not None else "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i in range(len(head))))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+%?", str(v)))))
                       for i, v in enumerate(r)))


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


def score(cols):
    if "text" not in cols:
        return -1
    return (len(cols) + (3 if "cat" in cols else 0) + (3 if "star" in cols else 0)
            + (2 if "seq" in cols else 0) + (2 if "proof" in cols else 0))


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:20]):
        cols = detect_columns(r or [], ALIASES, ORDER)
        sc = score(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


def open_book(f):
    if f.suffix.lower() == ".xls":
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
                out.append((name, rows[:20000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


def cat_of(v):
    s = norm(v)
    if not s:
        return None
    for c in CATS:
        if s == norm(c):
            return c
    best = None
    for c in CATS:
        for a in CAT_ALIAS[c]:
            a = norm(a)
            if a and a in s and (best is None or len(a) > best[0]):
                best = (len(a), c)
    return best[1] if best else None


def yesno(v):
    if v is None or isinstance(v, bool):
        if isinstance(v, bool):
            return v
        return None
    if isinstance(v, (int, float)):
        return True if v == 1 else (False if v == 0 else None)
    s = norm(v)
    if not s:
        return None
    if s in YES:
        return True
    if s in NO:
        return False
    if s.startswith("是") or s.startswith("★") or s.startswith("星"):
        return True
    if s.startswith("否") or s.startswith("非") or s.startswith("不是"):
        return False
    return None


def hits_fuzzy(text):
    t = str(text or "")
    got = [w for w in FUZZY_WORDS if w in t]
    got.sort(key=len, reverse=True)
    keep = []
    for w in got:
        if not any(w != k and w in k for k in keep):
            keep.append(w)
    return list(dict.fromkeys(keep))


def hits_excl(text):
    t = str(text or "")
    out = []
    for kind, pat in EXCL:
        if re.search(pat, t) and kind not in [k for k, _ in out]:
            out.append((kind, re.search(pat, t).group(0)))
    return out


def short(text, n=40):
    s = str(text or "").replace("\n", " ").strip()
    return s if dw(s) <= n else s[:max(n - 1, 1)] + "…"


def split_proof(text):
    parts = [p.strip() for p in re.split(r"[、，,；;/\n]+", str(text or "")) if p.strip()]
    return parts or []


# ---------- 解析 ----------

def parse_rows(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        text = str(g("text") or "").strip()
        first = text or str(g("cat") or "").strip()
        if first.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        seq_raw = g("seq")
        seq = "" if seq_raw is None else str(seq_raw).strip()
        if isinstance(seq_raw, float) and seq_raw == int(seq_raw):
            seq = str(int(seq_raw))
        out.append({
            "row": i + 1,
            "seq": seq,
            "text": text,
            "cat_raw": str(g("cat") or "").strip(),
            "cat": cat_of(g("cat")),
            "star_raw": g("star"),
            "star": yesno(g("star")),
            "plus_raw": g("plus"),
            "plus": bool(yesno(g("plus"))),
            "proof": str(g("proof") or "").strip(),
            "note": str(g("note") or "").strip(),
        })
    return out


# ---------- 分析 ----------

def analyze(items):
    problems, risks = [], []
    seq_rows = {}
    for it in items:
        if it["seq"]:
            seq_rows.setdefault(it["seq"], []).append(it["row"])

    for it in items:
        r = it["row"]
        if not it["text"]:
            problems.append({"lv": "✘", "row": r, "seq": it["seq"],
                             "what": "条款为空", "fix": "把这一条的条款内容填上；空行删掉"})
        if it["cat"] is None:
            problems.append({"lv": "✘", "row": r, "seq": it["seq"],
                             "what": f"类别认不出：{it['cat_raw'] or '（空）'}",
                             "fix": "类别只能写：" + "、".join(CATS)})
        if it["star"] is None:
            problems.append({"lv": "✘", "row": r, "seq": it["seq"],
                             "what": f"星号列空：{'' if it['star_raw'] is None else it['star_raw']}",
                             "fix": "填「是」或「否」；漏标一条星号条款就可能漏做实质响应，直接废标"})
        if not it["seq"]:
            problems.append({"lv": "⚠", "row": r, "seq": "",
                             "what": "序号空", "fix": "补上序号，方便和招标文件逐条对照"})
        elif len(seq_rows[it["seq"]]) > 1 and seq_rows[it["seq"]][0] == r:
            problems.append({"lv": "✘", "row": r, "seq": it["seq"],
                             "what": f"序号 {it['seq']} 重复（第 {'、'.join(map(str, seq_rows[it['seq']]))} 行）",
                             "fix": "序号要和招标文件一一对应；重复要么是抄重了，要么是漏改序号，都会漏条款"})

    # 分类汇总
    cats = []
    total = len(items)
    for c in CATS + [UNCLASSIFIED]:
        sub = [it for it in items if (it["cat"] or UNCLASSIFIED) == c]
        star = sum(1 for it in sub if it["star"] is True)
        plus = sum(1 for it in sub if it["plus"])
        n_risk = 0
        cats.append({"cat": c, "n": len(sub), "star": star, "plus": plus, "risk": n_risk,
                     "pct": (len(sub) * 100.0 / total) if total else 0.0})
    idx = {c["cat"]: c for c in cats}

    stars = [it for it in items if it["star"] is True]
    pluses = [it for it in items if it["plus"]]

    # 星号 + 加分项 冲突
    for it in items:
        if it["star"] is True and it["plus"]:
            risks.append({"lv": "⚠", "kind": "标记冲突", "row": it["row"], "seq": it["seq"],
                          "cat": it["cat"] or UNCLASSIFIED, "text": it["text"],
                          "what": "同时标了星号和加分项",
                          "fix": "星号是废标项、加分项是得分项，性质冲突；核对招标文件，只保留一种"})
            idx[it["cat"] or UNCLASSIFIED]["risk"] += 1

    # 模糊表述、排他性：全表扫（技术条款最集中，商务「合理」、服务「完善」也一样没法验收）
    for it in items:
        key = it["cat"] or UNCLASSIFIED
        ws_ = hits_fuzzy(it["text"])
        if ws_:
            words = "、".join(f"「{w}」" for w in ws_)
            risks.append({"lv": "⚠", "kind": "模糊表述", "row": it["row"], "seq": it["seq"],
                          "cat": it["cat"], "text": it["text"], "word": "、".join(ws_),
                          "what": f"用了{words}，没法量化也没法验收",
                          "fix": "；".join(dict.fromkeys(
                              FUZZY_FIX.get(w, "改成可量化、可核查的指标：写清数值、单位、检测标准")
                              for w in ws_))})
            idx[key]["risk"] += 1
        ex = hits_excl(it["text"])
        if ex:
            lv = "⚠" if MITIGATE.search(it["text"]) else "✘"
            if lv == "⚠":
                fix = ("写了「或同等/同等档次」，排他性风险降低，但仍建议改成功能或性能指标，"
                       "避免被质疑指定品牌")
            else:
                fix = ("排他性表述（品牌/型号/产地/专利导向），容易被质疑为指定供应商；"
                       "建议改成功能、性能、接口等可实现的技术指标，确需参考品牌的加「或同等档次」")
            risks.append({"lv": lv, "kind": "排他性", "row": it["row"], "seq": it["seq"],
                          "cat": it["cat"], "text": it["text"],
                          "word": "、".join(f"{k}（{w}）" for k, w in ex),
                          "what": "出现" + "、".join(f"「{w}」（{k}）" for k, w in ex), "fix": fix})
            idx[key]["risk"] += 1

    # 资格条件：证明材料、常见资格
    quals = []
    for it in items:
        if it["cat"] != "资格":
            continue
        topics = []
        for name, keys, sug in QUAL:
            if any(k in it["text"] for k in keys):
                topics.append((name, sug))
        has_proof = bool(it["proof"])
        quals.append({"seq": it["seq"], "row": it["row"], "text": it["text"],
                      "proof": it["proof"], "topics": [t[0] for t in topics], "star": it["star"] is True})
        if not has_proof:
            sug = "、".join(t[1] for t in topics) or "对应资格证明文件"
            risks.append({"lv": "⚠", "kind": "资格材料", "row": it["row"], "seq": it["seq"],
                          "cat": "资格", "text": it["text"],
                          "what": f"资格条款没写证明材料（{'/'.join(t[0] for t in topics) if topics else '未识别到常见资格类型'}）",
                          "fix": f"补上证明材料：{sug}"})
            idx["资格"]["risk"] += 1

    qual_present = set()
    for it in items:
        if it["cat"] != "资格":
            continue
        for name, keys, _sug in QUAL:
            if any(k in it["text"] for k in keys):
                qual_present.add(name)
    qual_missing = [name for name, _k, _s in QUAL if name not in qual_present]

    # 商务/交付/服务：必备条款
    all_text = "\n".join(it["text"] for it in items)
    missing = []
    for name, keys, lv, fix in REQUIRED:
        if not any(k in all_text for k in keys):
            missing.append({"name": name, "lv": lv, "fix": fix})

    # 响应材料
    materials = []
    for it in items:
        cat = it["cat"] or UNCLASSIFIED
        parts = split_proof(it["proof"])
        if cat == "资格":
            if not parts:
                sug = [s for name, keys, s in QUAL if any(k in it["text"] for k in keys)]
                parts = [f"（缺）{s}" for s in sug] or ["（缺）对应资格证明材料，待确认"]
            for p in parts:
                materials.append({"group": "资格", "name": p, "seq": it["seq"],
                                  "req": short(it["text"], 44),
                                  "note": "星号，不满足即废标" if it["star"] is True else ""})
        elif cat == "技术":
            if not parts:
                parts = ["技术响应说明（逐条应答）"]
            for p in parts:
                materials.append({"group": "技术", "name": p, "seq": it["seq"],
                                  "req": short(it["text"], 44),
                                  "note": "星号，必须逐条实质响应" if it["star"] is True
                                  else ("加分项，有则附上" if it["plus"] else "")})
        elif cat in ("商务", "交付", "服务"):
            if not parts:
                parts = {"商务": ["商务条款响应及承诺函"], "交付": ["交付进度计划"],
                         "服务": ["售后服务方案"]}[cat]
            for p in parts:
                materials.append({"group": "商务", "name": p, "seq": it["seq"],
                                  "req": short(it["text"], 44),
                                  "note": "星号，不满足即废标" if it["star"] is True
                                  else ("加分项，有则附上" if it["plus"] else "")})
    for name, note in GENERIC:
        materials.append({"group": "通用", "name": name, "seq": "通用", "req": "按招标文件格式",
                          "note": note})

    # 风险排序：✘ 在前，再按行号
    order = {"✘": 0, "⚠": 1, "·": 2}
    risks.sort(key=lambda x: (order.get(x["lv"], 3), x["row"]))
    problems.sort(key=lambda x: (order.get(x["lv"], 3), x["row"]))

    return {
        "items": items,
        "cats": cats,
        "stars": stars,
        "pluses": pluses,
        "quals": quals,
        "qual_missing": qual_missing,
        "problems": problems,
        "risks": risks,
        "missing": missing,
        "materials": materials,
        "total": total,
        "star_n": len(stars),
        "plus_n": len(pluses),
        "fuzzy_n": sum(1 for r in risks if r["kind"] == "模糊表述"),
        "excl_n": sum(1 for r in risks if r["kind"] == "排他性"),
        "qual_gap_n": sum(1 for r in risks if r["kind"] == "资格材料"),
    }


# ---------- Excel ----------

def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "gray": PatternFill("solid", fgColor="EDEDED"),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center"),
        "wrap": Alignment(vertical="top", wrap_text=True),
        "bold": Font(bold=True),
    }


def write_sheet(ws, title, note, head, rows, widths, fills=None, st=None):
    from openpyxl.utils import get_column_letter
    st = st or _styles()
    ws.append([title])
    ws["A1"].font = st["bold"].__class__(bold=True, size=12)
    if note:
        ws.append([note])
        ws.cell(ws.max_row, 1).alignment = st["wrap"]
        ws.merge_cells(start_row=ws.max_row, start_column=1, end_row=ws.max_row, end_column=len(head))
    ws.append(head)
    hr = ws.max_row
    for j in range(1, len(head) + 1):
        c = ws.cell(hr, j)
        c.font = st["bold"]
        c.fill = st["head"]
        c.alignment = st["center"]
        c.border = st["box"]
    for i, row in enumerate(rows):
        ws.append(row)
        r = hr + 1 + i
        for j in range(1, len(head) + 1):
            cell = ws.cell(r, j)
            cell.border = st["box"]
            cell.alignment = st["wrap"]
        f = fills[i] if fills and i < len(fills) else None
        if f:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = st[f]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate
    ws.auto_filter.ref = f"A{hr}:{get_column_letter(len(head))}{hr}"
    return hr


def build_parse_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "分类汇总"
    rows, fills = [], []
    for c in res["cats"]:
        if c["n"] == 0:
            continue
        rows.append([c["cat"], c["n"], f"{c['pct']:.1f}%", c["star"], c["plus"], c["risk"]])
        fills.append("red" if c["star"] and c["cat"] != UNCLASSIFIED else None)
    tot = [sum(c["n"] for c in res["cats"]), res["total"], "100.0%",
           res["star_n"], res["plus_n"], sum(c["risk"] for c in res["cats"])]
    rows.append(["合计", tot[1], "100.0%", tot[3], tot[4], tot[5]])
    fills.append("green")
    write_sheet(ws, f"需求分类汇总（共 {res['total']} 条，星号 {res['star_n']} 条）",
                meta["note"],
                ["类别", "条数", "占比", "星号条数", "加分项条数", "风险条数"],
                rows, [14, 10, 10, 12, 14, 12], fills, st)
    for r in range(4, 4 + len(rows)):
        ws.cell(r, 1).alignment = st["center"]

    ws2 = wb.create_sheet("星号条款")
    rows = [[it["seq"], it["cat"] or UNCLASSIFIED, it["text"],
             it["proof"] or "（未填）", it["note"] or "",
             "废标项：必须逐条实质响应，偏离要在偏离表里单独说明"] for it in res["stars"]]
    write_sheet(ws2, f"星号条款（{res['star_n']} 条，不满足即废标）",
                "星号条款是实质性要求：漏一条、负偏离一条都可能直接废标。逐条准备证明材料，响应表里单独标出来。",
                ["序号", "类别", "条款原文", "证明材料", "备注", "响应提示"],
                rows, [8, 10, 52, 24, 18, 38], ["red"] * len(rows), st)

    ws3 = wb.create_sheet("加分项")
    rows = [[it["seq"], it["cat"] or UNCLASSIFIED, it["text"], it["proof"] or "（未填）",
             "不响应不废标，但影响得分；有材料就附上"] for it in res["pluses"]]
    write_sheet(ws3, f"加分项（{res['plus_n']} 条）",
                "加分项不是废标项，但能拿的分别丢；算一下拿到这几分的成本值不值。",
                ["序号", "类别", "条款原文", "证明材料", "说明"],
                rows or [["—", "—", "表里没有标加分项的条款", "—", "—"]], [8, 10, 52, 24, 34], None, st)

    ws4 = wb.create_sheet("资格条件")
    rows, fills = [], []
    for q in res["quals"]:
        rows.append([q["seq"], q["text"], q["proof"] or "（未填）",
                     "有" if q["proof"] else "缺", "、".join(q["topics"]) or "未识别到常见资格类型",
                     "星号" if q["star"] else ""])
        fills.append(None if q["proof"] else "yellow")
    write_sheet(ws4, f"资格条件（{len(res['quals'])} 条）",
                "资格条件不满足是废标；每条都要有对应证明材料，且材料要在有效期内、名称和投标人一致。",
                ["序号", "条款原文", "证明材料", "有没有材料", "匹配的常见资格", "星号"],
                rows or [["—", "表里没有资格类条款", "", "", "", ""]],
                [8, 52, 26, 12, 26, 8], fills, st)

    ws5 = wb.create_sheet("逐条")
    rows = [[it["seq"], it["cat"] or UNCLASSIFIED, it["text"],
             "是" if it["star"] else ("否" if it["star"] is False else "（空）"),
             "是" if it["plus"] else "否", it["proof"], it["note"]] for it in res["items"]]
    fills = ["red" if it["star"] is True else None for it in res["items"]]
    write_sheet(ws5, f"逐条明细（{res['total']} 条）",
                "原样保留表里的每一条，方便和招标文件对号；红色是星号条款。",
                ["序号", "类别", "条款", "星号", "加分项", "证明材料", "备注"],
                rows, [8, 10, 56, 8, 10, 26, 18], fills, st)

    wb.save(str(out))


def build_risk_xlsx(out, res, meta):
    from openpyxl import Workbook
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "风险清单"
    rows, fills = [], []
    for r in res["risks"]:
        rows.append([r["lv"], r["kind"], r["seq"], r["cat"], r["text"], r["what"], r["fix"]])
        fills.append("red" if r["lv"] == "✘" else "yellow")
    for m in res["missing"]:
        rows.append([m["lv"], "缺失条款", "—", "商务/交付", "（表里没找到这一项）",
                     f"没有{ m['name'] }", m["fix"]])
        fills.append("red" if m["lv"] == "✘" else "yellow")
    for name in res["qual_missing"]:
        rows.append(["·", "常见资格缺失", "—", "资格",
                     f"（资格条款里没有「{name}」）",
                     f"常见资格条件里没有「{name}」",
                     "确认招标文件是否另有要求；如果确实没要求，可以不准备，但建议在澄清阶段问一句"])
        fills.append("gray")
    write_sheet(ws, f"风险清单（{len(rows)} 条）",
                "✘ 必须处理（废标或做不出响应）、⚠ 留意（容易被质疑或算不清成本）、· 看一眼。"
                "只解析你给的表，价格和条款合规性不在这里判断。",
                ["级别", "类型", "序号", "类别", "条款原文", "问题", "建议"],
                rows or [["", "", "", "", "", "没发现风险", ""]],
                [6, 14, 8, 10, 46, 34, 56], fills, st)

    ws2 = wb.create_sheet("模糊表述")
    rows = []
    for r in res["risks"]:
        if r["kind"] != "模糊表述":
            continue
        rows.append([r["seq"], r["cat"], r["text"], r.get("word", ""), r["fix"]])
    write_sheet(ws2, f"模糊表述（{res['fuzzy_n']} 条）",
                "「良好」「先进」「满足使用」这类词没法量化也没法验收：投标时容易写成空话，评标时也容易被扣分。"
                "建议在澄清阶段要求量化，或自己在响应里补上可核查的指标。",
                ["序号", "类别", "条款原文", "命中的词", "建议改法"],
                rows or [["—", "—", "没发现模糊表述", "—", "—"]],
                [8, 10, 56, 14, 56], ["yellow"] * len(rows), st)

    ws3 = wb.create_sheet("排他性")
    rows, fills = [], []
    for r in res["risks"]:
        if r["kind"] != "排他性":
            continue
        rows.append([r["seq"], r["cat"], r["text"], r.get("word", ""),
                     "✘ 容易质疑" if r["lv"] == "✘" else "⚠ 已写或同等", r["fix"]])
        fills.append("red" if r["lv"] == "✘" else "yellow")
    write_sheet(ws3, f"排他性表述（{res['excl_n']} 条）",
                "指定品牌、型号、产地、专利，本质上是把别的供应商挡在门外。可能是采购人真有偏好，"
                "也可能只是抄了别家的参数——都可以在质疑期内提出来。",
                ["序号", "类别", "条款原文", "命中的词", "判断", "建议"],
                rows or [["—", "—", "没发现排他性表述", "—", "—", "—"]],
                [8, 10, 56, 14, 14, 56], fills, st)

    ws4 = wb.create_sheet("缺失条款")
    rows, fills = [], []
    for m in res["missing"]:
        rows.append([m["name"], m["lv"], f"表里没有「{m['name']}」相关条款", m["fix"]])
        fills.append("red" if m["lv"] == "✘" else "yellow")
    write_sheet(ws4, f"缺失条款（{len(res['missing'])} 项）",
                "商务和交付这几项缺了，报价、排期、验收都会悬空；要么在澄清阶段问，要么在响应里按惯例先承诺。",
                ["条款项", "级别", "问题", "建议"],
                rows or [["—", "—", "六项必备条款都在", "—"]],
                [14, 8, 40, 66], fills, st)

    ws5 = wb.create_sheet("校验问题")
    rows, fills = [], []
    for p in res["problems"]:
        rows.append([p["row"], p["seq"], p["lv"], p["what"], p["fix"]])
        fills.append("red" if p["lv"] == "✘" else "yellow")
    write_sheet(ws5, f"校验问题（{len(res['problems'])} 条）",
                "表本身的问题：类别不在枚举内、星号列空、序号重复、条款为空。先修好这些，统计才准。",
                ["Excel 行号", "序号", "级别", "问题", "怎么改"],
                rows or [["—", "—", "—", "表没发现问题", "—"]],
                [10, 10, 8, 44, 60], fills, st)

    wb.save(str(out))


def build_mat_xlsx(out, res, meta):
    from openpyxl import Workbook
    st = _styles()
    wb = Workbook()

    def rows_of(group):
        return [[i + 1, m["name"], m["seq"], m["req"], m["note"], "☐ 待准备"]
                for i, m in enumerate([x for x in res["materials"] if x["group"] == group])]

    ws = wb.active
    ws.title = "总清单"
    mats = res["materials"]
    rows = [[i + 1, m["group"], m["name"], m["seq"], m["req"], m["note"], "☐ 待准备"]
            for i, m in enumerate(mats)]
    fills = ["red" if "星号" in m["note"] else None for m in mats]
    write_sheet(ws, f"响应材料总清单（{len(mats)} 项）",
                meta["note"] + "　状态那一列打印出来手工打勾；星号条款对应的材料是废标项。",
                ["序号", "分组", "材料名称", "依据条款序号", "要求摘要", "说明", "状态"],
                rows, [8, 8, 34, 12, 44, 34, 12], fills, st)

    for title, group in (("资格材料", "资格"), ("技术材料", "技术"), ("商务材料", "商务"), ("通用材料", "通用")):
        w = wb.create_sheet(title)
        rws = rows_of(group)
        write_sheet(w, f"{title}（{len(rws)} 项）", None,
                    ["序号", "材料名称", "依据条款序号", "要求摘要", "说明", "状态"],
                    rws or [["—", "没有对应条款", "—", "—", "—", "—"]],
                    [8, 36, 12, 46, 34, 12], None, st)
    wb.save(str(out))


def build_summary(res):
    print(f"共 {res['total']} 条需求：", end="")
    print("、".join(f"{c['cat']} {c['n']}" for c in res["cats"] if c["n"]))
    s = "、".join(f"{c['cat']} {c['star']}" for c in res["cats"] if c["star"])
    print(f"星号条款 {res['star_n']} 条" + (f"（{s}）" if s else ""))
    print(f"加分项 {res['plus_n']} 条；模糊表述 {res['fuzzy_n']} 条；排他性 {res['excl_n']} 条；"
          f"资格条件缺证明材料 {res['qual_gap_n']} 条；缺失商务/交付条款 {len(res['missing'])} 项", end="")
    if res["missing"]:
        print("（" + "、".join(m["name"] for m in res["missing"]) + "）")
    else:
        print()
    if res["qual_missing"]:
        print("常见资格里没有：" + "、".join(res["qual_missing"]))
    print(f"表本身的问题 {len(res['problems'])} 条；条款风险 {len(res['risks'])} 条"
          f"（另有缺失条款 {len(res['missing'])} 项）")


# ---------- 命令 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm")
    sheets = open_book(f)
    pick = None
    if a.sheet:
        for name, rows in sheets:
            if name == a.sheet:
                pick = (name, rows)
                break
        if pick is None:
            raise hk.UserError(f"没有叫「{a.sheet}」的表；这个文件里有：{'、'.join(n for n, _ in sheets)}")
    else:
        best = (-1, None)
        for name, rows in sheets:
            _, _, sc = find_header(rows)
            if sc > best[0]:
                best = (sc, (name, rows))
        if best[0] < 0:
            raise hk.UserError("没找到需求表：表头里要有「条款」或「条款内容」这一列")
        pick = best[1]
    name, rows = pick
    hrow, cols, sc = find_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到表头：要有「条款」列（序号、类别、是否星号、证明材料有更好），"
                           "表头放在前几行，别合并单元格")
    return f, name, rows, hrow, cols


def cmd_parse(a):
    f, sheet, rows, hrow, cols = load(a)
    items = parse_rows(rows, hrow, cols)
    if not items:
        raise hk.UserError(f"「{sheet}」里只有表头，没有条款；先跑 sample 看看表该怎么填")
    res = analyze(items)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "需求解析表.xlsx")
    x2 = hk.new_path(out_dir / "风险清单.xlsx")
    x3 = hk.new_path(out_dir / "响应材料清单.xlsx")
    note = f"数据来源：{f.name}（工作表「{sheet}」），共 {res['total']} 条。只解析这张表，不联网核对招标公告。"
    build_parse_xlsx(x1, res, {"note": note})
    build_risk_xlsx(x2, res, {"note": note})
    build_mat_xlsx(x3, res, {"note": note})

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(NAME[r] for r in ORDER if r in cols))
    if "star" not in cols:
        print("⚠ 没认出「是否星号」列：星号统计会是 0，确认表头写的是什么")
    if "cat" not in cols:
        print("⚠ 没认出「类别」列：全部会归到未分类")
    if "proof" not in cols:
        print("⚠ 没认出「证明材料」列：资格条款会全部提示缺材料，确认表头写的是什么")
    build_summary(res)

    hot = [r for r in res["risks"] if r["lv"] == "✘"][:5]
    if hot:
        print("\n最该先处理的：")
        for r in hot:
            print(f"  ✘ 第 {r['row']} 行（序号 {r['seq'] or '—'}）：{r['what']}")
    for m in res["missing"]:
        if m["lv"] == "✘":
            print(f"  ✘ 缺「{m['name']}」条款")

    print("\n已生成：")
    print(f"  {x1}")
    print("    分类汇总、星号条款、加分项、资格条件、逐条")
    print(f"  {x2}")
    print("    风险清单、模糊表述、排他性、缺失条款、校验问题")
    print(f"  {x3}")
    print("    总清单、资格材料、技术材料、商务材料、通用材料（带勾选框）")
    print(f"\n星号条款 {res['star_n']} 条先做：一条一条对证明材料，缺的先补。"
          "改过表之后重新跑一次，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    """内置小例子自检：统计算得对不对、识别准不准，不依赖任何文件"""
    print("内置例子自检（采购需求解析）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def I(seq, cat, text, star="否", plus="否", proof="", row=0):
        return {"row": row, "seq": str(seq), "text": text, "cat_raw": cat, "cat": cat_of(cat),
                "star_raw": star, "star": yesno(star), "plus_raw": plus, "plus": bool(yesno(plus)),
                "proof": proof, "note": ""}

    print("\n例子 1：类别和是/否的认法")
    ok(cat_of("资格") == "资格" and cat_of("资格条件") == "资格", "「资格」「资格条件」→ 资格")
    ok(cat_of("技术要求") == "技术" and cat_of("技术参数") == "技术", "「技术要求」「技术参数」→ 技术")
    ok(cat_of("商务") == "商务" and cat_of("交付") == "交付" and cat_of("服务") == "服务", "商务 / 交付 / 服务 都认")
    ok(cat_of("价格") is None, "「价格」不在五个枚举里 → 认不出")
    ok(yesno("是") is True and yesno("★") is True and yesno(1) is True, "是 / ★ / 1 → 星号")
    ok(yesno("否") is False and yesno(0) is False and yesno("") is None, "否 / 0 → 非星号；空 → 不知道")

    print("\n例子 2：模糊表述（长词优先，不重复报）")
    got = hits_fuzzy("系统运行稳定、高效节能，满足使用要求")
    ok(sorted(got) == sorted(["满足使用", "稳定", "高效"]), f"命中 {got}（应 满足使用/稳定/高效）")
    got = hits_fuzzy("主要设备须采用国内领先品牌，性能优良")
    ok(got == ["国内领先", "优良"], f"「国内领先」命中后不再单报「领先」：{got}")
    ok(hits_fuzzy("设备噪声不高于 65dB(A)，并提供检测报告") == [], "有具体数值的条款不误报")

    print("\n例子 3：排他性")
    e = hits_excl("冷水机组品牌须为约克或同等档次产品")
    ok(any(k == "参考品牌" for k, _ in e), f"「或同等档次」→ 参考品牌：{[k for k, _ in e]}")
    ok(MITIGATE.search("冷水机组品牌须为约克或同等档次产品") is not None, "写了「或同等」→ 风险降一档")
    ok(hits_excl("交付地点：甲方指定项目现场") == [], "「指定项目现场」不误报成指定品牌")
    ok(any(k == "品牌/型号" for k, _ in hits_excl("主要设备须采用国内领先品牌")), "「品牌」→ 品牌/型号")

    print("\n例子 4：汇总、星号、必备条款")
    items = [
        I(1, "资格", "具有独立法人资格，提供营业执照", "否", "否", "营业执照", 1),
        I(2, "资格", "提供近一年经审计的财务报告", "否", "否", "", 2),
        I(3, "技术", "系统运行稳定、高效", "是", "否", "检测报告", 3),
        I(4, "技术", "主机须为进口品牌或同等档次", "否", "是", "彩页", 4),
        I(5, "商务", "付款方式：预付 30%，验收后付 60%", "否", "否", "", 5),
        I(6, "交付", "合同签订后 60 日历天内完成交付", "是", "否", "进度计划", 6),
    ]
    r = analyze(items)
    ok(r["total"] == 6 and r["star_n"] == 2, f"共 {r['total']} 条、星号 {r['star_n']} 条（应 6 / 2）")
    ok(r["fuzzy_n"] == 1, f"模糊表述 {r['fuzzy_n']} 条（第 3 行「稳定」「高效」算 1 条，应 1 条）")
    ok(r["excl_n"] == 1, f"排他性 {r['excl_n']} 条（第 4 行进口品牌 + 或同等，算 1 条）")
    ok(r["qual_gap_n"] == 1, "第 2 行资格条款没写证明材料 → 1 条")
    ok([m["name"] for m in r["missing"]] == ["质保期", "验收标准", "违约责任", "投标有效期"],
       f"缺的必备条款：{[m['name'] for m in r['missing']]}（应 质保期/验收标准/违约责任/投标有效期）")
    ok(any("无重大违法记录" == n for n in r["qual_missing"]), "常见资格里没有「无重大违法记录」")
    ok(r["cats"][0]["cat"] == "资格" and r["cats"][0]["n"] == 2, "资格类 2 条")

    print("\n例子 5：表本身的问题")
    bad = [I(1, "资格", "营业执照", "否", "否", "", 7),
           I(1, "技术", "提供设备清单", "", "否", "", 8),
           I(2, "价格", "报价不得高于预算", "否", "否", "", 9),
           I(3, "交付", "", "否", "否", "", 10)]
    r2 = analyze(bad)
    lv = [(p["lv"], p["what"]) for p in r2["problems"]]
    ok(any("重复" in w for _l, w in lv), "序号 1 重复 → 报 ✘")
    ok(any("星号列空" in w for _l, w in lv), "星号列空 → 报 ✘")
    ok(any("类别认不出" in w for _l, w in lv), "类别「价格」→ 报 ✘")
    ok(any("条款为空" in w for _l, w in lv), "条款为空 → 报 ✘")
    ok(sum(1 for p in r2["problems"] if p["lv"] == "✘") == 4, f"共 4 条 ✘（实际 {len(r2['problems'])} 条问题）")

    print("\n例子 6：响应材料清单")
    ok(any(m["group"] == "通用" for m in r["materials"]), "生成通用材料（投标函、授权书等）")
    ok(any(m["group"] == "资格" and m["name"] == "营业执照" for m in r["materials"]), "资格材料带出营业执照")
    ok(any("缺" in m["name"] for m in r["materials"] if m["group"] == "资格"), "资格缺材料的标了「（缺）」")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：类别/星号认法、模糊词、排他性、汇总、必备条款、表校验、材料清单都对。")
    return 0


SAMPLE = [
    # 序号, 类别, 条款, 是否星号, 是否加分项, 证明材料, 备注
    (1, "资格", "投标人须提供营业执照（副本）复印件并加盖公章", "否", "否", "营业执照副本", ""),
    (2, "资格", "具有独立法人资格，注册资本不低于人民币 500 万元", "否", "否", "营业执照、验资报告", ""),
    (3, "资格", "具备建筑机电安装工程专业承包二级及以上资质", "否", "否", "资质证书", ""),
    (4, "资格", "近三年具有不少于 3 个同类项目业绩，单项合同金额 100 万元以上", "否", "否", "合同及验收报告", ""),
    (5, "资格", "提供近一年经审计的财务报告", "否", "否", "", "故意不给证明材料"),
    (6, "资格", "依法缴纳社会保险，提供近三个月社保缴纳证明", "是", "否", "社保缴纳证明", "星号"),
    (7, "技术", "空调机组制冷量不小于 120kW，能效比不低于 3.2", "否", "否", "检测报告", ""),
    (8, "技术", "系统运行稳定、高效节能，满足使用要求", "否", "否", "", "模糊表述：稳定 / 高效 / 满足使用"),
    (9, "技术", "控制界面友好，操作便捷", "否", "否", "", "模糊表述：便捷"),
    (10, "技术", "主要设备须采用国内领先品牌，性能优良", "是", "否", "产品彩页", "星号 + 模糊 + 指定品牌"),
    (11, "技术", "冷水机组须为约克或同等档次产品", "否", "否", "产品彩页", "指定品牌（写了或同等）"),
    (12, "技术", "压缩机须采用螺杆式，并提供型式试验报告", "否", "是", "型式试验报告", "加分项"),
    (13, "技术", "设备噪声不高于 65dB(A)，并提供第三方检测报告", "是", "否", "第三方检测报告", "星号"),
    (14, "技术", "系统设计先进、布局合理", "否", "否", "", "模糊表述：先进 / 合理"),
    (15, "技术", "提供设备选型计算书和系统图", "否", "否", "选型计算书、系统图", ""),
    (16, "技术", "所投产品具有节能产品认证证书", "否", "是", "节能产品认证证书", "加分项"),
    (17, "商务", "投标报价应合理、完整，采用固定总价", "否", "否", "", "模糊表述：合理"),
    (18, "商务", "付款方式：合同签订后预付 30%，到货验收后支付 60%，质保期满支付 10%", "否", "否", "付款承诺", ""),
    (19, "商务", "质保期不少于 24 个月，自验收合格之日起计算", "是", "否", "质保承诺函", "星号"),
    (20, "商务", "投标有效期 90 天", "否", "否", "投标函", ""),
    (21, "商务", "逾期交货按合同总额每日 0.5‰ 支付违约金，累计不超过合同总额的 5%", "否", "否", "违约责任承诺", ""),
    (22, "商务", "投标人须具有良好的商业信誉和健全的财务会计制度", "否", "否", "", "模糊表述：良好"),
    (23, "商务", "投标文件须胶装成册，正本一份、副本四份", "否", "否", "", ""),
    (24, "交付", "合同签订后 60 日历天内完成供货、安装、调试", "是", "否", "实施进度计划", "星号"),
    (25, "交付", "交付地点：甲方指定项目现场", "否", "否", "", "「指定项目现场」不是指定品牌"),
    (26, "交付", "交货时提供装箱单、产品合格证、使用说明书", "否", "否", "装箱单、合格证、说明书", ""),
    (27, "交付", "交付进度须合理、及时，不影响项目总工期", "否", "否", "", "模糊表述：合理 / 及时"),
    (28, "交付", "设备须为全新未使用过的产品", "否", "否", "", ""),
    (29, "服务", "质保期内 2 小时响应、24 小时到场，提供 7×24 小时服务", "否", "否", "售后服务承诺", ""),
    (30, "服务", "售后服务方案完善，备品备件供应充足", "是", "否", "售后服务方案", "星号 + 模糊表述：完善 / 充足"),
]

SAMPLE_BAD = [
    (90, "价格", "投标报价不得高于采购预算 300 万元", "否", "否", "", "类别「价格」不在枚举里"),
    (91, "技术", "提供设备清单及技术资料", "", "否", "", "星号列空着"),
    (5, "商务", "投标保证金人民币 2 万元", "否", "否", "", "序号 5 和资格条款重复"),
    (92, "交付", "", "否", "否", "", "条款为空"),
    ("", "服务", "提供不少于 2 次现场培训", "否", "否", "", "序号为空"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "采购需求示例.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "采购需求示例.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    head = ["序号", "类别", "条款", "是否星号", "是否加分项", "证明材料", "备注"]
    wb = Workbook()

    ws = wb.active
    ws.title = "采购需求"
    ws["A1"] = "采购需求（示例，数字和条款都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = ("30 条：资格 6、技术 10、商务 7、交付 5、服务 2；星号 6 条、加分项 2 条、模糊表述 8 条、"
                "排他性 2 条；故意没写「验收标准」，5 号资格条款没填证明材料。")
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE, 5):
        for j, v in enumerate(row, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([6, 8, 62, 9, 11, 24, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A5"

    ws2 = wb.create_sheet("问题示例")
    ws2["A1"] = "问题示例表：故意留了 5 处问题，跑 parse --sheet 问题示例 看会不会被抓出来"
    ws2["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(head, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE_BAD, 4):
        for j, v in enumerate(row, 1):
            ws2.cell(i, j, v)
    for j, w in enumerate([6, 8, 52, 9, 11, 22, 34], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    print(f"已存：{out}（两张表：采购需求、问题示例）")
    print("「采购需求」30 条：资格 6、技术 10、商务 7、交付 5、服务 2。")
    print("跑完 parse 应该看到：星号 6 条、加分项 2 条、模糊表述 8 条、排他性 2 条、"
          "资格缺证明材料 1 条、缺失条款 1 项（验收标准）。")
    print("「问题示例」留了 5 处问题（类别不在枚举、星号列空、序号重复、条款为空、序号为空），用来试校验。")
    print("\n接着跑：parse 采购需求示例.xlsx　和　parse 采购需求示例.xlsx --sheet 问题示例")
    print("　　　　check（内置例子自检）")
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
    print("汉字宽度按东亚字符算，终端乱码时换成 UTF-8 编码再跑。")
    print("只用 openpyxl 和标准库，不需要 pandas、docx、联网。")
    print("这个技能在本机运行：不联网、不查招标公告、不用 Key、不上传数据。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="xq.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("parse", help="解析采购需求表，出需求解析表、风险清单、响应材料清单")
    c.add_argument("file", help="采购需求表（xlsx）")
    c.add_argument("--sheet", help="Excel 里有多张表时指定哪一张是需求表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="内置小例子自检：统计、模糊词、排他性、必备条款、表校验")
    c = s.add_parser("sample", help="造示例：30 条采购需求 + 问题示例表")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"parse": cmd_parse, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
