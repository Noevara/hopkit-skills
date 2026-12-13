"""拒稿复盘的规则和计算：五类原因、拒稿类型和应对、复盘.json 的核对、复盘表的记录、反复出现的老问题。

只用标准库。命令行在 reject_review.py；网页版（AI 工作台）也直接用这里的函数。
"""

from __future__ import annotations

import datetime as _dt
import re

# 五类原因（课上讲的五大高频拒稿原因）。名字不要改：复盘表、网页版都按这几个字存。
REASONS: dict[str, dict] = {
    "选题价值": {
        "desc": "研究问题本身不够新、不够重要，或对这本期刊的读者不够有意思",
        "signals": "lack of novelty、incremental、limited significance、not of broad interest、创新性不足、意义不大",
        "check": ["引言最后一段能一句话说清：之前没人做到什么、这篇做到了什么",
                  "和近 3 年最相近的 3 篇工作逐条比过区别，写进引言或讨论",
                  "投稿前用「模拟审稿」看一遍新意对比"],
    },
    "方法缺陷": {
        "desc": "实验设计、样本量、对照、统计、验证不够，结论站不住",
        "signals": "sample size、control、statistical analysis、validation、not convincing、样本量、对照、统计方法、说服力不足",
        "check": ["样本量、对照组、重复次数、统计方法都写清了理由",
                  "审稿人最可能要的补充实验（消融、对照、外部验证）先做了或说明了为什么不做",
                  "结论没有超出数据能支持的范围"],
    },
    "写作表达": {
        "desc": "写得不清楚、结构乱、语言问题多、图表看不懂，或说法过头",
        "signals": "unclear、hard to follow、language、English editing、overstated、表述不清、语言问题、结构混乱",
        "check": ["请一位没参与课题的同学读摘要和引言，能复述出这篇做了什么",
                  "英文稿投稿前做过一遍润色，术语前后统一",
                  "每张图表单独拿出来也看得懂，图注写全"],
    },
    "期刊错配": {
        "desc": "稿件不在期刊的范围里，或和期刊的定位、读者不对口",
        "signals": "out of scope、not suitable for this journal、better suited to a specialized journal、不符合本刊范围、建议改投",
        "check": ["读过目标期刊近一年发的 5 篇同类文章，确认这类工作他们在发",
                  "对照期刊官网的 Aims & Scope，cover letter 里写清为什么适合这本刊",
                  "用「选刊」排一下冲刺、匹配、保底三档"],
    },
    "格式硬伤": {
        "desc": "字数、格式、参考文献、伦理或数据声明、重复率这类硬性要求没满足",
        "signals": "format、word limit、author guidelines、ethics approval、data availability、similarity、格式不符、超字数、查重",
        "check": ["按作者须知逐项核对字数、图表数、参考文献格式",
                  "伦理批件、知情同意、数据可用性、利益冲突、作者贡献声明都齐了",
                  "投稿前用「投稿前格式自查」查一遍，自己查过重复率"],
    },
}
NO_REASON = "没写原因"      # 信里没说具体原因（直接拒稿常见）
COURTESY = "客套话"          # 感谢、结束语这类不是原因的段
LABELS = (*REASONS, NO_REASON, COURTESY)
WEIGHTS = ("致命", "重要", "次要")

# 拒稿类型：key → 名称、说明、应对
DECISIONS: dict[str, dict] = {
    "desk": {
        "name": "直接拒稿（Desk reject）",
        "meaning": "编辑看完就拒了，没有送外审。多半和期刊错配、选题价值或格式硬伤有关，不说明研究本身不行。",
        "do": ["一般不申诉，也不用在这本刊上花更多时间",
               "看编辑给的理由：说不在范围里，就换一本更对口的期刊；说创新性不够，先把引言里的「新在哪」写清楚",
               "按新期刊的作者须知改格式、重写 cover letter，一两周内改投"],
    },
    "reject": {
        "name": "审稿后拒稿（Reject）",
        "meaning": "送审后被拒。审稿意见是这次最值钱的东西：它告诉你下一位审稿人可能会挑什么。",
        "do": ["先放一两天，再逐条看哪些是真问题",
               "能改的先改，不要原样转投：同一领域很可能再遇到同一位审稿人",
               "觉得审稿人明显误解、编辑又留了口子，可以礼貌申诉，但成功率不高，多数时候改投更快"],
    },
    "resubmit": {
        "name": "拒稿可重投（Reject & resubmit）",
        "meaning": "形式上是拒稿，其实是机会：编辑愿意再看一次大改后的稿子。",
        "do": ["按意见大改，改不了的地方准备好理由",
               "重投时附逐条回复，cover letter 写明是重投稿和原稿件编号",
               "逐条回复可以用「审稿意见处理」的「修改后重投：逐条回复」起草"],
    },
    "major": {
        "name": "大修（Major revision）",
        "meaning": "这不是拒稿：按期限把意见逐条改好、回复好，录用的机会很大。",
        "do": ["先看修改期限，排好补实验的时间",
               "用「审稿意见处理」的「修改后重投：逐条回复」逐条起草回复",
               "做不到的要求，写清理由和替代办法，不要回避"],
    },
    "unclear": {
        "name": "看不出",
        "meaning": "信里没写清是哪种结果。",
        "do": ["可以客气地写信问编辑：稿件是否还可以修改后重投"],
    },
}
DESTS = ("改投其他期刊", "修改后重投原刊", "按大修逐条回复", "申诉", "先大改再决定")
MAX_LESSONS = 3
MAX_POINTS = 8

MOOD = ("被拒稿难受是正常的，几乎每个做研究的人都被拒过。先照顾好自己，再动手改；"
        "如果难受持续两周以上、影响到吃饭睡觉，可以去学校的心理咨询中心聊聊。")


class UserError(Exception):
    pass


def _ws(s: str) -> str:
    return re.sub(r"\s+", " ", s or "").strip()


def _t(x) -> str:
    return x.strip() if isinstance(x, str) else ""


def decision_key(v) -> str:
    """模型或用户写的类型（中文名、英文、key 都行）→ key；认不出返回 ""。"""
    s = _t(v).lower()
    if not s:
        return ""
    if s in DECISIONS:
        return s
    for k, d in DECISIONS.items():
        if s == d["name"].lower():
            return k
    if "desk" in s or "直接拒" in s or "退稿" in s and "审" not in s:
        return "desk"
    if "resubmi" in s or "可重投" in s or "重投" in s:
        return "resubmit"
    if "major" in s or "大修" in s:
        return "major"
    if "看不出" in s or "unclear" in s:
        return "unclear"
    if "reject" in s or "拒" in s:
        return "reject"
    return ""


# ---------- 核对模型（或 AI 助手）填的 复盘.json ----------

def check(rec: dict, heads: list[dict], letter: dict[int, str]) -> tuple[list[str], dict[str, list[str]]]:
    """heads：程序拆好的条目 [{编号, 审稿人, 意见段}]；letter：{段号: 原文}。
    返回 (整体问题, {编号: 这条的问题})；都为空就是通过。"""
    errs: list[str] = []
    items: dict[str, list[str]] = {}
    if not isinstance(rec, dict):
        return ["最外层应该是一个对象：{\"期刊\", \"拒稿类型\", \"类型依据\", \"意见\", \"这次的教训\", \"下一步\"}"], {}
    k = decision_key(rec.get("拒稿类型"))
    if not k:
        errs.append("「拒稿类型」只能是：" + "、".join(d["name"] for d in DECISIONS.values()))
    elif k != "unclear":
        basis = rec.get("类型依据")
        if not isinstance(basis, dict) or not _t(basis.get("原文")):
            errs.append("「类型依据」要写 {\"段\": 段号, \"原文\": \"从拒稿信里逐字复制、说明结果的那句话\"}；信里实在看不出就把拒稿类型写成「看不出」")
        else:
            q = _ws(basis["原文"])
            whole = _ws(" ".join(letter.values()))
            if q not in whole:
                errs.append(f"「类型依据」的原文「{q[:60]}」在拒稿信里找不到，要逐字复制")
    raw = rec.get("意见")
    got: dict[str, dict] = {}
    if not isinstance(raw, list):
        errs.append("「意见」应该是列表，每条程序拆好的意见都要有一项")
        raw = []
    for x in raw:
        if isinstance(x, dict) and _t(x.get("编号")):
            got.setdefault(_t(x["编号"]), x)
    want = [h["编号"] for h in heads]
    miss = [i for i in want if i not in got]
    if miss:
        errs.append(f"缺了 {'、'.join(miss)} 这几条")
    extra = [i for i in got if i not in want]
    if extra:
        errs.append(f"{'、'.join(extra)} 不是程序拆出的编号，删掉")
    real = 0
    for i in want:
        x = got.get(i)
        if x is None:
            continue
        p: list[str] = []
        lab = _t(x.get("原因"))
        if lab not in LABELS:
            p.append("「原因」只能是：" + "、".join(LABELS))
        elif lab != COURTESY:
            real += 1
            if not _t(x.get("要点")):
                p.append("「要点」没写：用一句中文概括这条说了什么")
            if lab != NO_REASON:
                if _t(x.get("分量")) not in WEIGHTS:
                    p.append("「分量」只能是：致命、重要、次要")
                if not _t(x.get("下一版怎么改")):
                    p.append("「下一版怎么改」没写：写一句具体能做的事")
        if p:
            items[i] = p
    if want and got and not real:
        errs.append("每一条都标成了「客套话」：说明拒稿结果或原因的那段不是客套话，要归到原因里（信里没说原因就标「没写原因」）")
    les = rec.get("这次的教训")
    if not isinstance(les, list) or not [s for s in les if _t(s)]:
        errs.append(f"「这次的教训」写 1～{MAX_LESSONS} 句，每句一件下次投稿前能做的事")
    elif len([s for s in les if _t(s)]) > MAX_LESSONS:
        errs.append(f"「这次的教训」最多 {MAX_LESSONS} 句，挑最要紧的")
    nxt = rec.get("下一步")
    if not isinstance(nxt, dict) or _t(nxt.get("去向")) not in DESTS:
        errs.append("「下一步」写 {\"去向\": …, \"理由\": …}，去向只能是：" + "、".join(DESTS))
    elif not _t(nxt.get("理由")):
        errs.append("「下一步」的「理由」没写")
    return errs, items


def normalize(rec: dict, heads: list[dict]) -> dict:
    """核对通过后整理成固定结构：编号、审稿人、意见段以程序拆的为准。"""
    by = {_t(x.get("编号")): x for x in rec.get("意见") or [] if isinstance(x, dict)}
    items = []
    for h in heads:
        x = by.get(h["编号"], {})
        lab = _t(x.get("原因"))
        lab = lab if lab in LABELS else NO_REASON
        items.append({"编号": h["编号"], "审稿人": h["审稿人"], "意见段": list(h["意见段"]), "原因": lab,
                      "分量": _t(x.get("分量")) if lab not in (COURTESY, NO_REASON) and _t(x.get("分量")) in WEIGHTS else "",
                      "要点": _t(x.get("要点")), "下一版怎么改": _t(x.get("下一版怎么改")) if lab != COURTESY else ""})
    basis = rec.get("类型依据") if isinstance(rec.get("类型依据"), dict) else {}
    nxt = rec.get("下一步") if isinstance(rec.get("下一步"), dict) else {}
    return {"期刊": _t(rec.get("期刊")), "题目": _t(rec.get("题目")), "日期": _t(rec.get("日期")),
            "拒稿类型": decision_key(rec.get("拒稿类型")) or "unclear",
            "类型依据": {"段": basis.get("段"), "原文": _t(basis.get("原文"))} if _t(basis.get("原文")) else None,
            "意见": items, "这次的教训": [_t(s) for s in rec.get("这次的教训") or [] if _t(s)][:MAX_LESSONS],
            "下一步": {"去向": _t(nxt.get("去向")), "理由": _t(nxt.get("理由"))}}


# ---------- 统计 ----------

def counts(items: list[dict]) -> dict[str, int]:
    """五类原因各几条（客套话、没写原因不算）。"""
    out = {r: 0 for r in REASONS}
    for it in items:
        if it.get("原因") in out:
            out[it["原因"]] += 1
    return out


def main_reasons(items: list[dict]) -> list[str]:
    """主要原因：有「致命」的类；没有就取条数最多的类（并列都算）；一条原因都没有返回 []。"""
    fatal = [r for r in REASONS if any(it.get("原因") == r and it.get("分量") == "致命" for it in items)]
    if fatal:
        return fatal
    c = counts(items)
    top = max(c.values()) if c else 0
    return [r for r, n in c.items() if n and n == top]


def record(rec: dict, today: str = "", source: str = "拒稿信", rid: str = "") -> dict:
    """一次拒稿在复盘表里的一行（网页版存在服务器上，Codex 存在 拒稿复盘表.xlsx 里）。
    rid：这次复盘的固定编号（同一次重新生成时用它替换旧记录）。"""
    items = rec["意见"]
    pts = [f"{it['编号']} {it['要点']}（{it['原因']}{'·' + it['分量'] if it['分量'] else ''}）"
           for it in items if it["原因"] in REASONS and it["要点"]]
    return {"id": rid, "日期": rec.get("日期") or today or _dt.date.today().isoformat(), "期刊": rec.get("期刊", ""),
            "题目": rec.get("题目", ""), "拒稿类型": rec.get("拒稿类型") or "unclear", "原因": counts(items),
            "主要原因": main_reasons(items), "要点": pts[:MAX_POINTS], "教训": list(rec.get("这次的教训") or []),
            "去向": (rec.get("下一步") or {}).get("去向", ""), "来源": source}


def clean_record(x) -> dict | None:
    """读回来的一行（xlsx 隐藏页、服务器存的、用户手填的）整理成标准结构；不像一行记录就返回 None。"""
    if not isinstance(x, dict):
        return None
    c = x.get("原因") if isinstance(x.get("原因"), dict) else {}
    cnt = {}
    for r in REASONS:
        try:
            cnt[r] = max(0, min(99, int(c.get(r) or 0)))
        except (TypeError, ValueError):
            cnt[r] = 0
    date = _t(x.get("日期"))[:10]
    if not re.fullmatch(r"\d{4}-\d\d-\d\d", date):
        return None
    lst = lambda v, n, m: [_t(s)[:m] for s in v if _t(s)][:n] if isinstance(v, list) else []  # noqa: E731
    main = [r for r in lst(x.get("主要原因"), 5, 10) if r in REASONS]
    rid = _t(x.get("id"))
    return {"id": rid if re.fullmatch(r"[\w-]{1,40}", rid) else "",
            "日期": date, "期刊": _t(x.get("期刊"))[:200], "题目": _t(x.get("题目"))[:300],
            "拒稿类型": decision_key(x.get("拒稿类型")) or "unclear", "原因": cnt,
            "主要原因": main or [r for r, n in cnt.items() if n and n == max(cnt.values())],
            "要点": lst(x.get("要点"), MAX_POINTS, 300), "教训": lst(x.get("教训"), MAX_LESSONS + 2, 300),
            "去向": _t(x.get("去向"))[:40], "来源": _t(x.get("来源"))[:10] or "拒稿信"}


def merge(history: list[dict], new: dict) -> list[dict]:
    """把这一次并进历史：同一次复盘（id 相同；没有 id 时同一天、同期刊、同题目）重新生成时替换，不重复记。"""
    def same(h):
        if h.get("id") and new.get("id"):
            return h["id"] == new["id"]
        return (h["日期"], h["期刊"], h["题目"]) == (new["日期"], new["期刊"], new["题目"])
    return [h for h in history if not same(h)] + [new]


# 拒稿信里的称呼、落款：不是意见，不拆成条目
_GREET = re.compile(r"^(?:dear\s|尊敬的|亲爱的|.{0,20}(?:老师|先生|女士|博士|教授|同学|作者|同志)\s*[，,：:]?$)", re.I)
_CLOSE = re.compile(r"^(?:yours\s+(?:sincerely|faithfully|truly)|sincerely(?:\s+yours)?|faithfully|(?:with\s+)?(?:best|kind|warm|warmest)"
                    r"\s+(?:regards|wishes)|best|regards|cheers)\s*(?:[,，.。!！].*)?$|^(?:此致|顺祝|祝好|祝(?:研究|工作|科研)?顺利|敬礼)",
                    re.I | re.S)


def _short(u: dict) -> bool:
    return not u["标记"] and len(u["文本"].strip()) <= 80


def _section_has_body(units: list[dict], k: int) -> bool:
    """从 k 往后到下一个审稿人 / 文件之前，有没有像意见的正文（带条目标记或比较长）。"""
    while k < len(units) and units[k]["类别"] not in ("审稿人", "文件"):
        if units[k]["类别"] == "正文" and not _short(units[k]):
            return True
        k += 1
    return False


def mark_courtesy(units: list[dict]) -> list[dict]:
    """把称呼标成「称呼」、落款及其后的签名标成「落款」（类别改掉，就不会被拆成条目）。原地改，也返回。"""
    seen: set[str] = set()
    for u in units:
        if u["类别"] == "文件":
            seen = set()
        if u["类别"] == "正文":
            if u["审稿人"] not in seen and len(u["文本"]) <= 60 and not u["标记"] and _GREET.match(u["文本"].strip()):
                u["类别"] = "称呼"
            seen.add(u["审稿人"])
    i = 0
    while i < len(units):
        u = units[i]
        i += 1
        if not (u["类别"] == "正文" and _short(u) and _CLOSE.match(u["文本"].strip())):
            continue
        u["类别"] = "落款"
        while i < len(units):   # 落款后面的签名、职务、日期
            v = units[i]
            if v["类别"] == "文件" or not _short(v) or (v["类别"] == "审稿人" and _section_has_body(units, i + 1)):
                break
            if v["类别"] in ("正文", "审稿人", "小标题"):
                v["类别"] = "落款"
            i += 1
    return units


def old_issues(history: list[dict]) -> list[dict]:
    """每类原因在几次拒稿里出现过，按次数排；出现 2 次及以上的标「老问题」。"""
    hist = sorted(history, key=lambda h: h["日期"])
    out = []
    for r in REASONS:
        hit = [h for h in hist if h["原因"].get(r) or r in h["主要原因"]]
        if not hit:
            continue
        last = hit[-1]
        out.append({"原因": r, "次数": len(hit), "共": len(hist), "老问题": len(hit) >= 2,
                    "最近": f"{last['日期']} {last['期刊']}".strip(), "自查": REASONS[r]["check"],
                    "说明": REASONS[r]["desc"]})
    out.sort(key=lambda o: (-o["次数"], list(REASONS).index(o["原因"])))
    return out


def reminder(history: list[dict]) -> list[str]:
    """下次投稿前的提醒（几行文字）；没有记录返回 []。"""
    if not history:
        return []
    iss = old_issues(history)
    old = [o for o in iss if o["老问题"]]
    lines = [f"你的拒稿复盘表里有 {len(history)} 次记录。"]
    if old:
        lines.append("反复出现的老问题：" + "；".join(f"{o['原因']}（{o['共']} 次里有 {o['次数']} 次）" for o in old) + "。")
        pick = old
    elif iss:
        lines.append("上次的主要问题：" + "、".join(o["原因"] for o in iss[:2]) + "。")
        pick = iss[:2]
    else:
        return lines
    lines.append("投稿前对照自查：")
    lines += [f"- {o['原因']}：{s}" for o in pick for s in o["自查"]]
    return lines


def checklist(rec: dict, history: list[dict]) -> list[tuple[str, list[str]]]:
    """下次投稿前自查：这次出现的原因 + 历史老问题，每类 3 条。"""
    want = [r for r in REASONS if counts(rec["意见"])[r]]
    for o in old_issues(history):
        if o["老问题"] and o["原因"] not in want:
            want.append(o["原因"])
    return [(r, REASONS[r]["check"]) for r in want]


# ---------- 复盘报告（Markdown；Word 由 reject_review.py 转） ----------

def report_md(rec: dict, history: list[dict]) -> str:
    """history 是包含这一次在内的全部记录。"""
    d = DECISIONS[rec["拒稿类型"]]
    items = rec["意见"]
    cnt = counts(items)
    main = main_reasons(items)
    L = ["# 拒稿复盘", ""]
    for k, v in (("期刊", rec.get("期刊")), ("题目", rec.get("题目")), ("日期", rec.get("日期")), ("结果", d["name"])):
        if v:
            L.append(f"- **{k}**：{v}")
    if rec.get("类型依据"):
        L.append(f"- **信里的原话**：{rec['类型依据']['原文']}")
    L += ["", "## 这是哪种拒稿、怎么应对", "", d["meaning"], ""]
    L += [f"- {s}" for s in d["do"]]
    L += ["", "## 拒稿原因归到五类", ""]
    if any(cnt.values()):
        L += ["| 原因 | 条数 | 其中致命 | 这类问题是什么 |", "|---|---|---|---|"]
        for r, n in cnt.items():
            fatal = sum(1 for it in items if it["原因"] == r and it["分量"] == "致命")
            L.append(f"| {r} | {n or '—'} | {fatal or '—'} | {REASONS[r]['desc']} |")
        L += ["", f"**主要原因：{'、'.join(main)}**"]
    else:
        L.append("信里没有写具体原因。直接拒稿最常见的是期刊错配和选题价值，可以对照下面的自查清单看一看。")
    L += ["", "## 逐条", ""]
    for it in items:
        if it["原因"] == COURTESY:
            continue
        tag = it["原因"] + (f" · {it['分量']}" if it["分量"] else "")
        L.append(f"- **{it['编号']}**（{it['审稿人']}）· {tag}：{it['要点']}")
        if it["下一版怎么改"]:
            L.append(f"  - 下一版：{it['下一版怎么改']}")
    L += ["", "## 这次的教训", ""]
    L += [f"{i}. {s}" for i, s in enumerate(rec["这次的教训"], 1)]
    nxt = rec["下一步"]
    L += ["", "## 下一步", "", f"**{nxt['去向']}**：{nxt['理由']}"]
    if nxt["去向"] == "改投其他期刊":
        L.append("")
        L.append("改投前可以用「选刊」重新排候选期刊，用「投稿前格式自查」按新期刊的作者须知查一遍。")
    L += ["", "## 下次投稿前自查", ""]
    for r, ck in checklist(rec, history):
        L.append(f"**{r}**")
        L += [f"- □ {s}" for s in ck]
        L.append("")
    if len(history) >= 2:
        iss = old_issues(history)
        L += [f"## 我的拒稿复盘表（累计 {len(history)} 次）", ""]
        old = [o for o in iss if o["老问题"]]
        if old:
            L.append("反复出现的老问题：" + "；".join(f"**{o['原因']}**（{o['次数']} 次，最近一次 {o['最近']}）" for o in old))
        else:
            L.append("几次拒稿的原因都不一样，没有反复出现的老问题。")
        L.append("")
    L += ["---", "", MOOD, ""]
    return "\n".join(L)


def summary_lines(rec: dict, history: list[dict]) -> list[str]:
    """网页版结果卡片上的几行。"""
    d = DECISIONS[rec["拒稿类型"]]
    cnt = counts(rec["意见"])
    main = main_reasons(rec["意见"])
    head = f"{d['name']}：" + ("主要原因是" + "、".join(main) if main else "信里没写具体原因")
    out = [head, "归类：" + ("、".join(f"{r} {n}" for r, n in cnt.items() if n) or "—")]
    out.append(f"下一步：{rec['下一步']['去向']}。{rec['下一步']['理由']}")
    out.append("这次的教训：")
    out += [f"- {s}" for s in rec["这次的教训"]]
    old = [o for o in old_issues(history) if o["老问题"]]
    if old:
        out.append("复盘表里的老问题：" + "；".join(f"{o['原因']}（{o['共']} 次里 {o['次数']} 次）" for o in old))
    return out
