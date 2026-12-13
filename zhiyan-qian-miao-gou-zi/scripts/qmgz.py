"""前 3 秒钩子检查：读口播稿（视频、句序、句子、起始秒、时长秒），按视频切出前 3 秒，
算字数、语速、句子数，按内置词表判钩子类型（疑问、数字、痛点、反差、悬念、利益），
查时间轴不连续、句子为空、语速越界、前 3 秒违禁词、前 3 秒没有钩子、前 3 秒字数超限；
出钩子检查表、问题清单、改写骨架三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from decimal import Decimal, InvalidOperation
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("前 3 秒按「起始秒小于 3」的句子整句算，跨过 3 秒的那句也整句算进去；"
            "钩子类型是按词表判的字面结果，一句话可能命中多类，取词表顺序里靠前的那类作主类型；"
            "骨架是改写参考，不是平台规则。")

WINDOW = Decimal("3")            # 前 3 秒
TOL = Decimal("0.2")             # 时间轴容差
RATE_SLOW = Decimal("3")
RATE_FAST = Decimal("8")
MAX_CHARS = 30                   # 前 3 秒字数上限

TYPE_ORDER = ("疑问", "数字", "痛点", "反差", "悬念", "利益")
HOOK_WORDS = {
    "疑问": ("吗", "为什么", "怎么", "如何", "？", "?", "难道", "是不是", "要不要", "哪", "谁"),
    "数字": None,   # 用正则：数字、%、万、倍
    "痛点": ("难", "贵", "累", "亏", "踩坑", "坑", "焦虑", "麻烦", "头疼", "加班", "没钱",
             "掉头发", "白干", "返工"),
    "反差": ("却", "反而", "没想到", "竟然", "结果", "偏偏", "其实"),
    "悬念": ("最后", "秘密", "真相", "居然", "究竟", "到底", "没想到"),
    "利益": ("免费", "省", "赚", "送", "优惠", "白嫖", "打折", "立减", "返现", "0元", "零元", "不花钱"),
}
NUM_RE = re.compile(r"\d|[%％]|[万倍]")

BAD_WORDS = {
    "极限词": ("最好", "最佳", "最强", "最优", "最低价", "最便宜", "最高级", "最有效", "最安全",
               "全网最低", "全网第一", "史上最", "销量第一", "排名第一", "行业第一", "第一品牌",
               "国家级", "世界级", "顶级", "顶尖", "极致", "唯一", "独家", "首创", "首选",
               "绝对", "100%", "百分百", "万能", "永久", "终身免费", "驰名商标"),
    "医疗功效": ("治疗", "治愈", "根治", "药到病除", "疗效", "抗癌", "防癌", "降血压", "降血糖",
                 "降血脂", "消炎", "杀菌", "无副作用", "包治", "特效", "处方药", "医用",
                 "减肥", "瘦身", "美白", "祛斑", "生发", "壮阳", "增强免疫力", "排毒", "养胃"),
    "诱导互动": ("点赞", "点关注", "关注我", "评论", "转发", "收藏", "双击", "扣1", "扣 1",
                 "评论区", "私信", "加群", "进群", "一键三连", "抽奖", "点赞过", "关注后"),
    "站外导流": ("微信", "薇信", "威信", "VX", "QQ", "qq群", "淘宝", "拼多多", "抖音口令",
                 "小红书号", "公众号", "二维码", "手机号", "电话", "加V", "主页有", "简介里",
                 "私域", "外部链接", "网址"),
}
BAD_LEVEL = {"极限词": "✘", "医疗功效": "✘", "诱导互动": "⚠", "站外导流": "⚠"}
BAD_FIX = {
    "极限词": "改成具体参数或使用体验；有检测报告就写编号",
    "医疗功效": "只讲个人经历，不承诺效果；医疗、保健、减肥类内容要有资质",
    "诱导互动": "前 3 秒别用利益换互动，把引导放到结尾",
    "站外导流": "删掉联系方式、二维码、平台名和口令",
}

# ---------- 表头 ----------

ALIASES = {
    "vid": ("视频", "视频号", "视频名", "视频名称", "作品", "作品名", "标题", "编号"),
    "idx": ("句序", "序号", "第几句", "句号", "句子序号", "排序"),
    "text": ("句子", "文案", "内容", "口播", "文本", "这句话", "口播内容", "台词"),
    "start": ("起始秒", "开始秒", "起始时间", "开始时间", "起始", "起始（秒）", "开始（秒）", "秒"),
    "dur": ("时长秒", "时长", "秒数", "持续", "持续时间", "时长（秒）", "这句话时长"),
}
ORDER = ["vid", "idx", "text", "start", "dur"]
NAME = {"vid": "视频", "idx": "句序", "text": "句子", "start": "起始秒", "dur": "时长秒"}

PUNCT = set("，。！？；：、,.!?;:…—–-～~“”‘’\"'（）()《》〈〉【】[]「」『』·•/\\%％+＋=＝×*&@#￥$")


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


def score_cols(cols):
    if "text" not in cols or "start" not in cols:
        return -1
    return (len(cols) * 2 + (2 if "dur" in cols else 0) + (2 if "vid" in cols else 0)
            + (1 if "idx" in cols else 0))


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        if not r:
            continue
        cols = detect_columns(r, ALIASES, ORDER)
        sc = score_cols(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


# ---------- 读文件 ----------

def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        import csv
        import io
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


# ---------- 解析 ----------

def parse_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip().replace("，", ",").replace(" ", "")
    if not s:
        return None
    m = re.fullmatch(r"(\d{1,3}):([0-5]?\d(?:\.\d+)?)", s)
    if m:
        return Decimal(m.group(1)) * 60 + Decimal(m.group(2))
    m = re.fullmatch(r"(-?\d+(?:\.\d+)?)(?:秒|s|S)?", s)
    if m:
        return Decimal(m.group(1))
    try:
        return Decimal(s.replace(",", ""))
    except (InvalidOperation, ValueError):
        raise ValueError(f"认不出数字：{v}")


def count_chars(s):
    return sum(1 for c in str(s or "") if not c.isspace() and c not in PUNCT)


ASCII_WORD = re.compile(r"^[A-Za-z0-9]+$")


def find_words(text, words):
    low = str(text or "").lower()
    hits = []
    for w in words:
        wl = w.lower()
        if ASCII_WORD.fullmatch(w):
            if re.search(rf"(?<![A-Za-z0-9]){re.escape(wl)}(?![A-Za-z0-9])", low):
                hits.append(w)
        elif wl in low:
            hits.append(w)
    # 「评论」和「评论区」同时命中时只留长的，报告不啰嗦
    return [w for w in hits if not any(w != o and w in o for o in hits)]


def parse_rows(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not r:
            continue

        def cell(role):
            j = cols.get(role)
            if j is None or j >= len(r):
                return None
            return r[j]

        text = str(cell("text") or "").strip()
        if not text and not str(cell("start") or "").strip() and not str(cell("dur") or "").strip():
            continue          # 整行空白（含空句行也保留：text 空但时间有数）
        try:
            start = parse_num(cell("start"))
        except ValueError:
            start = "bad"
        try:
            dur = parse_num(cell("dur"))
        except ValueError:
            dur = "bad"
        try:
            idx = int(float(str(cell("idx")).strip())) if str(cell("idx") or "").strip() else None
        except (TypeError, ValueError):
            idx = None
        out.append({
            "row": i + 1,
            "vid": str(cell("vid") or "").strip(),
            "idx": idx,
            "text": text,
            "start": start,
            "dur": dur,
        })
    return out


# ---------- 钩子 ----------

def hook_types(text):
    hits = []
    for t in TYPE_ORDER:
        if t == "数字":
            if NUM_RE.search(str(text or "")):
                hits.append(t)
        elif any(w in str(text or "") for w in HOOK_WORDS[t]):
            hits.append(t)
    return hits


# ---------- 计算 ----------

KIND_ORDER = ("时间轴不连续", "空句", "语速越界", "违禁词", "无钩子", "前3秒过长",
              "前3秒没有口播", "起始秒缺失", "起始秒为负", "时长缺失", "时长为 0 或负")
KIND_FIX = {
    "时间轴不连续": "把下一句的起始秒改成上一句结束的秒数，或者把两句合并；容差 0.2 秒",
    "空句": "补上这句话，或者删掉这一行",
    "语速越界": "偏慢就删口水话；偏快就减字，或者给这句多留半秒",
    "违禁词": "按词表改掉，见每条后面的类别说明",
    "无钩子": "前 3 秒换成疑问、数字、痛点、反差、悬念、利益里的一种，见「改写骨架」",
    "前3秒过长": "前 3 秒压到上限以内，一句话只说一个点",
    "前3秒没有口播": "第一句改到 0 秒开口，别留 3 秒空镜",
    "起始秒缺失": "补上这句从第几秒开始，时间轴才连得上",
    "起始秒为负": "起始秒不能小于 0；第一句从 0 秒开始",
    "时长缺失": "补上这句念多久，才能算语速和时间轴",
    "时长为 0 或负": "时长要大于 0，按实际念出来的秒数填",
}


def fmt0(x):
    if x is None:
        return "—"
    v = float(x)
    return str(int(v)) if abs(v - round(v)) < 1e-9 else f"{v:.1f}"


def fmt2(x):
    return "—" if x is None else f"{float(x):.2f}"


def analyze(items, cfg):
    groups = {}
    order = []
    for it in items:
        key = it["vid"] or "（未填视频）"
        if key not in groups:
            groups[key] = []
            order.append(key)
        groups[key].append(it)

    problems = []
    videos = []
    for vid in order:
        rows = groups[vid]

        def keyf(it):
            s = it["start"]
            if s is None or s == "bad":
                return (Decimal("1e9"), it["idx"] or 0, it["row"])
            return (s, it["idx"] or 0, it["row"])

        rows = sorted(rows, key=keyf)
        vprobs = []

        def add(kind, level, what, fix=None, row=None, idx=None):
            vprobs.append({"row": row if row is not None else 0, "vid": vid, "idx": idx,
                           "kind": kind, "level": level, "what": what,
                           "fix": fix or KIND_FIX[kind]})

        # 逐句
        for it in rows:
            it["chars"] = count_chars(it["text"])
            if not it["text"]:
                add("空句", "✘", "这一句是空的", row=it["row"], idx=it["idx"])
            if it["start"] == "bad":
                add("起始秒缺失", "✘", "起始秒写的不是数字", row=it["row"], idx=it["idx"])
                it["start"] = None
            elif it["start"] is None:
                add("起始秒缺失", "✘", "起始秒没填", row=it["row"], idx=it["idx"])
            elif it["start"] < 0:
                add("起始秒为负", "⚠", f"起始秒 {fmt0(it['start'])} 是负数，第一句从 0 秒开始",
                    row=it["row"], idx=it["idx"])
            if it["dur"] == "bad":
                add("时长缺失", "⚠", "时长写的不是数字", row=it["row"], idx=it["idx"])
                it["dur"] = None
            elif it["dur"] is None:
                add("时长缺失", "⚠", "时长没填，算不了语速", row=it["row"], idx=it["idx"])
            elif it["dur"] <= 0:
                add("时长为 0 或负", "⚠", f"时长 {fmt0(it['dur'])} 秒，算不了语速",
                    row=it["row"], idx=it["idx"])
            if it["dur"] is not None and it["dur"] > 0 and it["text"]:
                it["rate"] = it["chars"] / it["dur"]
                if it["rate"] < RATE_SLOW:
                    add("语速越界", "⚠",
                        f"「{it['text'][:18]}」{it['chars']} 字 ÷ {fmt0(it['dur'])} 秒 = "
                        f"{fmt2(it['rate'])} 字/秒，低于 3", row=it["row"], idx=it["idx"])
                elif it["rate"] > RATE_FAST:
                    add("语速越界", "⚠",
                        f"「{it['text'][:18]}」{it['chars']} 字 ÷ {fmt0(it['dur'])} 秒 = "
                        f"{fmt2(it['rate'])} 字/秒，高于 8", row=it["row"], idx=it["idx"])
            else:
                it["rate"] = None
            it["hooks"] = hook_types(it["text"])
            it["main"] = it["hooks"][0] if it["hooks"] else ""

        # 时间轴
        prev = None
        for it in rows:
            if prev is not None:
                if (prev["start"] is not None and prev["dur"] is not None and prev["dur"] > 0
                        and it["start"] is not None):
                    end = prev["start"] + prev["dur"]
                    diff = it["start"] - end
                    if abs(diff) > TOL:
                        if diff > 0:
                            what = (f"上一句到 {fmt0(end)} 秒结束，这一句从 {fmt0(it['start'])} 秒开始，"
                                    f"空了 {fmt2(diff)} 秒")
                        else:
                            what = (f"上一句到 {fmt0(end)} 秒结束，这一句从 {fmt0(it['start'])} 秒开始，"
                                    f"重叠 {fmt2(-diff)} 秒")
                        add("时间轴不连续", "⚠", what, row=it["row"], idx=it["idx"])
            prev = it

        # 前 3 秒
        first = [it for it in rows if it["start"] is not None and it["start"] < WINDOW]
        chars = sum(it["chars"] for it in first)
        if first:
            ends = [it["start"] + it["dur"] for it in first
                    if it["dur"] is not None and it["dur"] > 0]
            window = min(WINDOW, max(ends)) if ends else WINDOW
            if window <= 0:
                window = WINDOW
            rate = chars / window if chars else Decimal("0")
        else:
            window = None
            rate = None
            add("前3秒没有口播", "⚠", "第一句在 3 秒之后才开口，前 3 秒是空的", row=rows[0]["row"], idx=None)
        text_first = "".join(it["text"] for it in first)
        hit_order = []
        for it in first:
            for t in it["hooks"]:
                if t not in hit_order:
                    hit_order.append(t)
        main = next((t for t in TYPE_ORDER if t in hit_order), "")
        if first and not hit_order:
            add("无钩子", "⚠", f"前 3 秒没命中任何钩子类型（{chars} 字：「{text_first[:20]}」）",
                row=first[0]["row"], idx=first[0]["idx"])
        if first and chars > cfg["max_chars"]:
            add("前3秒过长", "⚠", f"前 3 秒 {chars} 字，超过 {cfg['max_chars']} 字",
                row=first[0]["row"], idx=first[0]["idx"])
        # 违禁词只扫前 3 秒
        for cat, words in BAD_WORDS.items():
            pool = tuple(words) + (tuple(cfg["extra"]) if cat == "极限词" else ())
            found = find_words(text_first, pool)
            if found:
                add("违禁词", BAD_LEVEL[cat],
                    f"前 3 秒命中{cat}：「{'、'.join(found)}」", BAD_FIX[cat],
                    row=first[0]["row"], idx=first[0]["idx"])

        levels = {p["level"] for p in vprobs}
        verdict = "不通过" if "✘" in levels else ("需整改" if "⚠" in levels else "通过")

        videos.append({
            "vid": vid, "rows": rows, "first": first, "n": len(rows), "n_first": len(first),
            "chars": chars, "window": window, "rate": rate, "hooks": hit_order, "main": main,
            "text": text_first, "n_problem": len(vprobs), "verdict": verdict,
        })
        problems.extend(vprobs)

    by_verdict = {v: sum(1 for x in videos if x["verdict"] == v) for v in ("通过", "需整改", "不通过")}
    return {
        "videos": videos,
        "problems": problems,
        "total_v": len(videos),
        "total_s": len(items),
        "by_verdict": by_verdict,
        "by_kind": {k: [p for p in problems if p["kind"] == k] for k in KIND_ORDER},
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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+%?", str(v)))))
                        for i, v in enumerate(r)))


def print_report(res, cfg, meta):
    print(f"读表：{meta['file']}（工作表「{meta['sheet']}」）")
    print("认出 " + str(len(meta["cols"])) + " 列：" + "、".join(NAME[r] for r in ORDER if r in meta["cols"]))
    print(f"共 {res['total_v']} 条视频、{res['total_s']} 句；前 3 秒上限 {cfg['max_chars']} 字；"
          "时间轴容差 0.2 秒；语速 4–6 字/秒正常，<3 或 >8 提醒")
    bv = res["by_verdict"]
    bad = sum(1 for p in res["problems"] if p["level"] == "✘")
    warn = sum(1 for p in res["problems"] if p["level"] == "⚠")
    print(f"通过 {bv['通过']}、需整改 {bv['需整改']}、不通过 {bv['不通过']}；"
          f"问题 {len(res['problems'])} 条（✘ {bad}、⚠ {warn}）")

    print("\n一、按视频看前 3 秒")
    rows = []
    for v in res["videos"][:15]:
        rows.append([v["vid"][:16], v["n"], v["n_first"], v["chars"], fmt2(v["rate"]),
                     "、".join(v["hooks"]) or "无", v["main"] or "无", v["verdict"]])
    if rows:
        print_table(["视频", "句数", "前3秒句数", "字数", "语速", "命中类型", "主类型", "结论"], rows)
    if len(res["videos"]) > 15:
        print(f"  （还有 {len(res['videos']) - 15} 条，见「钩子检查表」）")

    print("\n二、问题类型")
    rows = []
    for k in KIND_ORDER:
        ps = res["by_kind"][k]
        if not ps:
            continue
        rows.append([k, sum(1 for p in ps if p["level"] == "✘"),
                     sum(1 for p in ps if p["level"] == "⚠"), len(ps)])
    if rows:
        print_table(["问题类型", "✘", "⚠", "合计"], rows)
    else:
        print("  没发现问题。")

    if res["problems"]:
        print("\n三、要改的")
        for p in res["problems"][:12]:
            where = f"第 {p['row']} 行"
            if p["idx"] is not None:
                where += f" 第 {p['idx']} 句"
            print(f"  {p['level']} {p['vid']} {where}　{p['what']}")
        left = len(res["problems"]) - 12
        if left > 0:
            print(f"  （还有 {left} 条，见「问题清单」）")


# ---------- Excel ----------

def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "grey": PatternFill("solid", fgColor="F2F2F2"),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center"),
        "left": Alignment(vertical="top", wrap_text=True),
        "Font": Font,
    }


def sheet(wb, name, title, note, head, rows, widths, s, first=False):
    from openpyxl.styles import Alignment
    from openpyxl.utils import get_column_letter
    ws = wb.active if first else wb.create_sheet(name)
    ws.title = name
    ws["A1"] = title
    ws["A1"].font = s["Font"](bold=True, size=13)
    ws["A2"] = note
    ws["A2"].font = s["Font"](size=9, color="666666")
    ws["A2"].alignment = Alignment(vertical="top", wrap_text=True)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max(len(head), 1))
    ws.row_dimensions[2].height = 30
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = s["Font"](bold=True)
        c.fill = s["head"]
        c.alignment = s["center"]
        c.border = s["box"]
    for i, (vals, fill) in enumerate(rows, 4):
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            c.border = s["box"]
            c.alignment = s["left"]
            if fill:
                c.fill = fill
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"
    return ws


def build_check(out, res, cfg, meta):
    from openpyxl import Workbook
    s = _styles()
    fill_of = {"通过": s["green"], "需整改": s["yellow"], "不通过": s["red"]}
    head = ["视频", "句数", "前3秒句子数", "前3秒字数", "前3秒语速(字/秒)", "命中钩子类型",
            "主类型", "前3秒内容", "问题数", "结论"]
    rows = []
    for v in res["videos"]:
        rows.append(([v["vid"], v["n"], v["n_first"], v["chars"], fmt2(v["rate"]),
                      "、".join(v["hooks"]) or "无", v["main"] or "无", v["text"],
                      v["n_problem"], v["verdict"]], fill_of[v["verdict"]]))
    wb = Workbook()
    note = (f"数据来源：{meta['file']}（工作表「{meta['sheet']}」）；"
            f"前 3 秒按起始秒小于 3 的整句算；{DISCLAIM}")
    sheet(wb, "钩子检查", "前 3 秒钩子检查", note, head, rows,
          [16, 7, 11, 10, 13, 18, 9, 52, 7, 9], s, first=True)

    head2 = ["视频", "句序", "起始秒", "时长(秒)", "句子", "字数", "语速(字/秒)",
             "命中钩子类型", "主类型", "进前3秒"]
    rows2 = []
    for v in res["videos"]:
        first_rows = {x["row"] for x in v["first"]}
        for it in v["rows"]:
            in_first = "是" if it["row"] in first_rows else ""
            rows2.append(([v["vid"], it["idx"] if it["idx"] is not None else "",
                           fmt0(it["start"]), fmt0(it["dur"]), it["text"], it["chars"],
                           fmt2(it["rate"]), "、".join(it["hooks"]) or "", it["main"] or "",
                           in_first], None))
    sheet(wb, "逐句", "逐句钩子与语速", "一行一句；「进前3秒」是指这句的起始秒小于 3。",
          head2, rows2, [16, 7, 9, 9, 52, 7, 11, 18, 9, 9], s)
    wb.save(str(out))


def build_issues(out, res, cfg, meta):
    from openpyxl import Workbook
    s = _styles()
    head = ["序号", "行号", "视频", "句序", "问题类型", "等级", "说明", "建议改法"]
    fill_of = {"✘": s["red"], "⚠": s["yellow"], "·": s["grey"]}
    rows = []
    for i, p in enumerate(res["problems"], 1):
        rows.append(([i, p["row"], p["vid"], p["idx"] if p["idx"] is not None else "",
                      p["kind"], p["level"], p["what"], p["fix"]], fill_of[p["level"]]))
    wb = Workbook()
    note = f"数据来源：{meta['file']}；行号是原表里的行号，从 1 数。✘ 必须改、⚠ 留意。"
    sheet(wb, "问题清单", "问题清单", note, head, rows, [6, 7, 16, 7, 14, 6, 62, 50], s, first=True)

    s2 = _styles()
    ws = wb.create_sheet("统计")
    ws["A1"] = "按类型统计"
    ws["A1"].font = s2["Font"](bold=True, size=12)
    for j, h in enumerate(["问题类型", "✘", "⚠", "合计"], 1):
        c = ws.cell(3, j, h)
        c.font = s2["Font"](bold=True)
        c.fill = s2["head"]
        c.border = s2["box"]
        c.alignment = s2["center"]
    r = 4
    for k in KIND_ORDER:
        ps = res["by_kind"][k]
        if not ps:
            continue
        for j, v in enumerate([k, sum(1 for p in ps if p["level"] == "✘"),
                               sum(1 for p in ps if p["level"] == "⚠"), len(ps)], 1):
            ws.cell(r, j, v).border = s2["box"]
        r += 1
    for j, v in enumerate(["合计", sum(1 for p in res["problems"] if p["level"] == "✘"),
                           sum(1 for p in res["problems"] if p["level"] == "⚠"),
                           len(res["problems"])], 1):
        c = ws.cell(r, j, v)
        c.font = s2["Font"](bold=True)
        c.border = s2["box"]
    for j, w in enumerate([18, 7, 7, 8], 1):
        ws.column_dimensions[chr(64 + j)].width = w
    wb.save(str(out))


SKELETONS = {
    "疑问": [
        ("为什么【大多数人】在【这件事】上总是【卡住】？先别急着划走。", "科普、干货类，先抛问题"),
        ("【90%】的人把【A】和【B】搞反了，你知道差在哪吗？", "纠正误区，数字加问句"),
        ("如果只给你【30 秒】，你会先做【哪一步】？", "互动感强，适合口播"),
    ],
    "数字": [
        ("【3】个动作，让【每月账单】少花【200】块。", "方法清单、省钱类"),
        ("【90%】的人不知道，【这件事】其实只要【2】步。", "反常识加数字"),
        ("我用【30】天试了【5】种方法，只有【1】种真有用。", "测评、经验类"),
    ],
    "痛点": [
        ("【每天加班到 10 点】，【工资三年没涨】——问题不在你不努力。", "职场、成长类"),
        ("是不是【越省越穷】？钱都花在了【看不见的地方】。", "理财、消费类"),
        ("踩过【这个坑】的人都知道，【返工一次等于白干三天】。", "避坑、经验类"),
    ],
    "反差": [
        ("我以为【贵的就是好的】，结果【便宜那款反而更耐用】。", "测评、对比类"),
        ("看起来最忙的人，往往是【效率最低的那个】。", "观点类，先立后破"),
        ("大家都说【要早起】，我试过之后【反而更累了】。", "亲身经历类"),
    ],
    "悬念": [
        ("最后一步才是关键，前面全做对了也【没用】。", "教程、流程类"),
        ("关于【这件事】，有个秘密我一直没敢说。", "故事、揭秘类"),
        ("真相是：【你以为的原因，根本不是原因】。", "辟谣、深度类"),
    ],
    "利益": [
        ("免费给你一份【清单】，照着做就行。", "资料领取，引导到平台内"),
        ("学会这一招，每月省下【300】块。", "省钱、实用类"),
        ("今天下单送【运费险】，不满意直接退。", "带货、促销类"),
    ],
}


def build_skeleton(out, res, cfg, meta):
    from openpyxl import Workbook
    s = _styles()
    head = ["钩子类型", "序号", "句式骨架", "适用场景"]
    rows = []
    for t in TYPE_ORDER:
        for i, (tpl, scene) in enumerate(SKELETONS[t], 1):
            rows.append(([t, i, tpl, scene], None))
    wb = Workbook()
    note = ("【】里换成自己的对象、数字、结果；骨架只给结构，不保证适合所有品类；"
            "带货类要把承诺写实，别用绝对化用语。")
    sheet(wb, "按类型", "钩子句式骨架（6 类 × 3 条）", note, head, rows, [10, 6, 62, 34], s, first=True)

    head2 = ["视频", "当前主类型", "建议类型", "骨架 1", "骨架 2", "骨架 3"]
    rows2 = []
    for v in res["videos"]:
        suggest = v["main"] or "疑问"
        tpls = [t[0] for t in SKELETONS[suggest]]
        rows2.append(([v["vid"], v["main"] or "无", suggest, tpls[0], tpls[1], tpls[2]], None))
    sheet(wb, "按视频", "每条视频的改写骨架", "没命中的按「疑问」给；命中的按主类型给。",
          head2, rows2, [18, 10, 9, 46, 46, 46], s)
    wb.save(str(out))


# ---------- 命令 ----------

def load_book(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, getattr(a, "sheet", None))
    if getattr(a, "sheet", None):
        name, rows = sheets[0]
        hrow, cols, sc = find_header(rows)
        if hrow is None:
            raise hk.UserError(f"「{name}」里没找到表头：至少要有「句子」「起始秒」两列")
        return f, name, rows, hrow, cols
    best = (-1, None, None, None)
    for nm, rows in sheets:
        hrow, cols, sc = find_header(rows)
        if sc > best[0]:
            best = (sc, nm, rows, (hrow, cols))
    if best[0] < 0:
        raise hk.UserError("没找到口播稿：表头里要有「句子」和「起始秒」，再加视频、句序、时长秒更好")
    return f, best[1], best[2], best[3][0], best[3][1]


def load_extra(spec):
    if not spec:
        return []
    p = Path(spec).expanduser()
    if p.is_file():
        return [w.strip() for w in hk.read_text(p).splitlines() if w.strip()]
    return [w for w in re.split(r"[,，、;；\s]+", spec) if w.strip()]


def run_file(a, write):
    try:
        max_chars = int(a.max_chars)
    except (TypeError, ValueError):
        raise hk.UserError("--max-chars 要写整数")
    if max_chars <= 0:
        raise hk.UserError("--max-chars 要大于 0")
    cfg = {"max_chars": max_chars, "extra": load_extra(a.words)}

    f, sheet_name, rows, hrow, cols = load_book(a)
    items = parse_rows(rows, hrow, cols)
    if not items:
        raise hk.UserError(f"「{sheet_name}」里只有表头，没有句子；先跑 sample 看看表该怎么填")
    res = analyze(items, cfg)
    meta = {"file": f.name, "sheet": sheet_name, "cols": cols}
    print_report(res, cfg, meta)
    if not write:
        print("\n（体检模式：只列问题，不出文件；去掉 --dry-run 就出三份表）")
        return 0

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls1 = hk.new_path(out_dir / "钩子检查表.xlsx")
    xls2 = hk.new_path(out_dir / "问题清单.xlsx")
    xls3 = hk.new_path(out_dir / "改写骨架.xlsx")
    build_check(xls1, res, cfg, meta)
    build_issues(xls2, res, cfg, meta)
    build_skeleton(xls3, res, cfg, meta)
    print("\n已生成：")
    print(f"  {xls1}")
    print("    钩子检查（每视频前 3 秒：字数、语速、命中类型、主类型）+ 逐句")
    print(f"  {xls2}")
    print("    问题清单（行号 + 句序 + 类型 + 等级 + 怎么改）+ 按类型统计")
    print(f"  {xls3}")
    print("    改写骨架（6 类 × 3 条句式）+ 每条视频该用哪三条")
    print("\n改过稿子之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def check_file(a):
    if not a.file:
        return self_test()
    return run_file(a, write=not a.dry_run)


def self_test():
    print("内置例子自检（前 3 秒钩子检查）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def item(row, text, start, dur, vid="测试", idx=1):
        return {"row": row, "vid": vid, "idx": idx, "text": text,
                "start": start, "dur": dur}

    cfg = {"max_chars": 30, "extra": []}

    def run(items):
        return analyze(items, cfg)

    def kinds(r):
        return [p["kind"] for p in r["problems"]]

    print("\n例子 1：六类钩子怎么判")
    cases = [
        ("为什么你越努力越穷？", "疑问"),
        ("3 个方法，让你少走弯路", "数字"),
        ("太贵了，真的买不起", "痛点"),
        ("我以为很划算，结果反而更耐用", "反差"),
        ("最后一步才是关键", "悬念"),
        ("免费领一份清单", "利益"),
    ]
    for text, want in cases:
        got = hook_types(text)
        ok(got and got[0] == want, f"「{text}」→ 主类型 {want}（实际 {got or '无'}）")
    ok(hook_types("为什么 90% 的人都做错了")[:2] == ["疑问", "数字"],
       "一句命中两类：疑问 + 数字，主类型取靠前的疑问")
    ok(hook_types("今天天气不错") == [], "没有钩子词 → 空列表")

    print("\n例子 2：前 3 秒怎么切")
    items = [item(4, "第一句有钩子吗", Decimal("0"), Decimal("1.5"), idx=1),
             item(5, "第二句从下一秒开始", Decimal("1.5"), Decimal("1.5"), idx=2),
             item(6, "第三句在 3 秒整", Decimal("3.0"), Decimal("2"), idx=3),
             item(7, "第四句在 2.9 秒", Decimal("2.9"), Decimal("1"), idx=4)]
    r = run(items)
    v = r["videos"][0]
    ok(v["n_first"] == 3, f"起始秒 0、1.5、2.9 进前 3 秒（3.0 不进），实际 {v['n_first']} 句")
    ok(v["chars"] == count_chars("第一句有钩子吗") + count_chars("第二句从下一秒开始")
       + count_chars("第四句在 2.9 秒"), f"前 3 秒字数 {v['chars']}（按整句相加）")

    print("\n例子 3：语速和时间轴")
    r = run([item(4, "短句", Decimal("0"), Decimal("2")),
             item(5, "这一句稍微长一点点但也不算太长", Decimal("2.2"), Decimal("1")),
             item(6, "重叠的一句", Decimal("3.0"), Decimal("1"))])
    ks = kinds(r)
    ok("时间轴不连续" not in kinds(r),
       "空 0.2 秒、重叠 0.2 秒都正好在容差上，不报（要超过 0.2 才报）")
    r2 = run([item(4, "短句", Decimal("0"), Decimal("2")),
              item(5, "晚了一点", Decimal("2.21"), Decimal("1"))])
    ok(any(p["kind"] == "时间轴不连续" for p in r2["problems"]), "2.0 → 2.21，差 0.21 秒 → 报 ⚠")

    r = run([item(4, "一" * 100, Decimal("0"), Decimal("40"))])
    ok(any(p["kind"] == "语速越界" and "低于 3" in p["what"] for p in r["problems"]),
       "100 字 ÷ 40 秒 = 2.50 → 偏慢")
    r = run([item(4, "一" * 300, Decimal("0"), Decimal("30"))])
    ok(any(p["kind"] == "语速越界" and "高于 8" in p["what"] for p in r["problems"]),
       "300 字 ÷ 30 秒 = 10.00 → 偏快")
    r = run([item(4, "一" * 30, Decimal("0"), Decimal("10"))])
    ok("语速越界" not in kinds(r), "30 字 ÷ 10 秒 = 3.00 → 不报（低于 3 才报）")
    r = run([item(4, "一" * 80, Decimal("0"), Decimal("10"))])
    ok("语速越界" not in kinds(r), "80 字 ÷ 10 秒 = 8.00 → 不报（高于 8 才报）")

    print("\n例子 4：句子为空、时长缺失")
    r = run([item(4, "", Decimal("0"), Decimal("2")),
             item(5, "有内容的一句", Decimal("2"), Decimal("1.5"))])
    ok(any(p["kind"] == "空句" and p["level"] == "✘" for p in r["problems"]), "空句 → ✘")
    r = run([item(4, "没写时长", Decimal("0"), None)])
    ok(any(p["kind"] == "时长缺失" for p in r["problems"]), "时长空着 → ⚠")
    r = run([item(4, "时长是零", Decimal("0"), Decimal("0"))])
    ok(any(p["kind"] == "时长为 0 或负" for p in r["problems"]), "时长 0 → ⚠")
    r = run([item(4, "负数开始", Decimal("-1"), Decimal("2"))])
    ok(any(p["kind"] == "起始秒为负" for p in r["problems"]), "起始秒 -1 → ⚠")

    print("\n例子 5：无钩子、前 3 秒过长、前 3 秒没有口播")
    r = run([item(4, "今天随便聊两句", Decimal("0"), Decimal("2"))])
    ok(any(p["kind"] == "无钩子" for p in r["problems"]), "「今天随便聊两句」→ 无钩子 ⚠")
    r = run([item(4, "一" * 31, Decimal("0"), Decimal("5"))])
    ok(any(p["kind"] == "前3秒过长" for p in r["problems"]), "前 3 秒 31 字 → 超过 30，报 ⚠")
    r = run([item(4, "一" * 30, Decimal("0"), Decimal("5"))])
    ok("前3秒过长" not in kinds(r), "正好 30 字 → 不报")
    r = run([item(4, "第一句在 3 秒后", Decimal("3.0"), Decimal("2"))])
    ok(any(p["kind"] == "前3秒没有口播" for p in r["problems"]), "第一句从 3.0 秒开始 → 前 3 秒没有口播")

    print("\n例子 6：前 3 秒违禁词")
    r = run([item(4, "全网最低价的课程", Decimal("0"), Decimal("2"))])
    ok(any(p["kind"] == "违禁词" and p["level"] == "✘" and "极限词" in p["what"]
           for p in r["problems"]), "「全网最低」→ ✘ 极限词")
    r = run([item(4, "想学的加微信", Decimal("0"), Decimal("2"))])
    ok(any(p["kind"] == "违禁词" and "站外导流" in p["what"] for p in r["problems"]),
       "「加微信」→ ⚠ 站外导流")
    r = run([item(4, "第一句没问题", Decimal("0"), Decimal("2")),
             item(5, "第四条再说全网最低价", Decimal("3"), Decimal("2"), idx=2)])
    ok("违禁词" not in kinds(r), "违禁词不在前 3 秒 → 不报")

    print("\n例子 7：主类型和结论")
    r = run([item(4, "为什么 90% 的人都做错了", Decimal("0"), Decimal("1.5"), idx=1),
             item(5, "3 个方法告诉你", Decimal("1.5"), Decimal("1.5"), idx=2)])
    v = r["videos"][0]
    ok(v["hooks"] == ["疑问", "数字"], f"命中类型 {v['hooks']}（应 疑问、数字）")
    ok(v["main"] == "疑问", "主类型取词表里靠前的 疑问")
    ok(v["verdict"] == "通过", "没有 ✘ 和 ⚠ → 通过")
    ok(r["by_verdict"] == {"通过": 1, "需整改": 0, "不通过": 0},
       f"汇总计数 {r['by_verdict']}")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：六类钩子、多类取主、前 3 秒切片、时间轴 0.2 秒容差、语速 3/8 边界、"
          "空句、时长缺失、无钩子、字数上限、违禁词只扫前 3 秒、主类型和汇总都对。")
    return 0


SAMPLE_ROWS = [
    # (视频, 句序, 句子, 起始秒, 时长秒)
    ("咖啡店开业", 1, "为什么你越努力越穷？", 0, 1.5),
    ("咖啡店开业", 2, "3 个数字告诉你答案", 1.5, 1.5),
    ("咖啡店开业", 3, "先把成本算清楚，再谈情怀。", 3.0, 2.0),
    ("咖啡店开业", 4, "很多店死在房租上。", 5.0, 2.0),
    ("咖啡店开业", 5, "所以开业前先算三笔账。", 7.0, 2.0),
    ("健身账号", 1, "", 0, 2.0),
    ("健身账号", 2, "这个方法很多人都不知道。", 2.5, 2.0),
    ("健身账号", 3, "但是效果真的很差。", 4.5, 2.0),
    ("护肤账号", 1, "最后告诉你一个真相，我们家的面霜是全网最低的价格，而且只用最好的成分。", 0, 3.0),
    ("护肤账号", 2, "想要的评论区说一声。", 2.9, 2.0),
    ("职场账号", 1, "大家好，今天随便聊聊。", 0, 2.0),
    ("职场账号", 2, "说说我最近踩的坑。", 1.5, 2.0),
    ("职场账号", 3, "就这样吧。", 3.5, 2.0),
    ("职场账号", 4, "补充一句。", 5.5, 0),
    ("直播账号", 1, "今天讲讲怎么选品。", 3.0, 2.0),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "口播稿.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "口播稿.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "口播稿"
    ws["A1"] = "口播稿（示例，句子都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["视频", "句序", "句子", "起始秒", "时长秒"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_ROWS, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=(j == 3))
    for j, w in enumerate([14, 7, 66, 9, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "咖啡店开业：0–3 秒是「为什么…？」+「3 个数字」，疑问 + 数字，语速 6.0，没问题。",
        "健身账号：第一句空着；第二句 2.5 秒才开始，上一句 2.0 秒结束，时间轴空 0.5 秒；前 3 秒没有钩子。",
        "护肤账号：前 3 秒 41 字，过长、语速 13.67；有「全网最低」「最好」；第二句 2.9 秒开口，「评论区」诱导互动。",
        "职场账号：第二句和第一句重叠 0.5 秒；第三句 4 字 ÷ 2 秒 = 2.0 偏慢；第四句时长 0。",
        "直播账号：第一句 3.0 秒才开口，前 3 秒是空的。",
        "跑 check 口播稿.xlsx 看钩子检查表、问题清单和改写骨架。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 92

    wb.save(str(out))
    print(f"已存：{out}（5 条视频 15 句 + 说明）")
    print("故意留的：空句、时间轴空档和重叠、语速偏慢、时长 0、无钩子、前 3 秒过长、违禁词、前 3 秒没开口。")
    print("\n接着跑：check 口播稿.xlsx　（出钩子检查表、问题清单、改写骨架）")
    print("　　　　check 口播稿.xlsx --dry-run　（只列问题，不出文件）")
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
    p = argparse.ArgumentParser(prog="qmgz.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("check", help="不带文件时自检；带文件时检查前 3 秒钩子并出三份 Excel（--dry-run 只列问题）")
    c.add_argument("file", nargs="?", help="口播稿（xlsx/csv）；不写就是内置例子自检")
    c.add_argument("--sheet", help="口播稿在 Excel 的第几张表")
    c.add_argument("--max-chars", type=int, default=MAX_CHARS,
                   help=f"前 3 秒字数上限，默认 {MAX_CHARS}")
    c.add_argument("--words", help="追加违禁词，用逗号或顿号隔开；也可以给一个词表文件")
    c.add_argument("--dry-run", action="store_true", help="体检：只列问题，不出文件")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造示例：5 条视频 15 句，含空句、时间轴断档、无钩子等问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"check": check_file, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
