"""短视频发布前审核：读视频清单（视频号、标题、时长秒、封面文字、字幕字数、口播文案、
背景音乐、是否商用音乐、是否含二维码、是否含联系方式、是否含绝对化用语），按平台核对
时长上限，数标题和封面文字字数，算口播语速（字数 ÷ 时长，4–6 字/秒正常），核对字幕
字数与语速是否一致，扫极限词、医疗功效、诱导互动、站外导流，查二维码和联系方式的导流
风险、绝对化用语、非商用音乐、空标题、时长为 0；出审核表、问题清单、汇总三份 Excel。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("审核只按清单里填的内容算：字数按去掉空格和标点后的字符数，语速 = 口播字数 ÷ 时长；"
            "平台时长上限是常见建议值，最终以发布页提示和平台最新规则为准。")

# ---------- 口径 ----------

PLATFORMS = {
    "douyin": ("抖音", Decimal("60")),
    "xhs": ("小红书", Decimal("90")),
    "shipinhao": ("视频号", Decimal("60")),
}
PLAT_ALIAS = {
    "douyin": "douyin", "dy": "douyin", "抖音": "douyin", "抖音短视频": "douyin",
    "xhs": "xhs", "小红书": "xhs", "redbook": "xhs", "red": "xhs",
    "shipinhao": "shipinhao", "sph": "shipinhao", "视频号": "shipinhao",
    "wechat": "shipinhao", "微信": "shipinhao",
}

TITLE_MAX = 30
COVER_MAX = 12
RATE_SLOW = Decimal("3")
RATE_FAST = Decimal("8")
RATE_OK_LO = Decimal("4")
RATE_OK_HI = Decimal("6")
SUB_TOL = Decimal("0.2")          # 字幕语速和口播语速差超过 20% 提醒

YES = ("是", "有", "含", "y", "yes", "true", "1", "√", "对", "已", "有商用授权", "已授权")
NO = ("否", "无", "不含", "没", "没有", "n", "no", "false", "0", "×", "未", "未授权", "没授权")

# ---------- 词表 ----------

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
    "极限词": "改成具体参数或使用体验，比如「用了三个月，比之前那支更服帖」；有检测报告就写编号",
    "医疗功效": "只讲个人经历和过程，不承诺效果；医疗、保健、减肥类内容要有资质",
    "诱导互动": "别用利益换互动，把引导放进内容本身，结尾问一个真问题",
    "站外导流": "删掉联系方式、二维码、平台名和口令；成交走平台店铺或官方私信",
}

# ---------- 表头 ----------

ALIASES = {
    "vid": ("视频号", "视频编号", "编号", "序号", "视频id", "作品编号", "作品", "视频"),
    "title": ("标题", "视频标题", "标题文字", "文案标题", "题目", "视频名称"),
    "dur": ("时长秒", "时长", "视频时长", "秒数", "时长（秒）", "时长(秒)", "时长s", "总时长", "时长/秒"),
    "cover": ("封面文字", "封面文案", "封面标题", "封面字", "首图文字", "封面"),
    "sub": ("字幕字数", "字幕", "字幕数", "字幕总字数", "字幕字符数"),
    "script": ("口播文案", "口播稿", "口播", "文案内容", "解说词", "话术", "文稿", "文案"),
    "bgm": ("背景音乐", "bgm", "音乐", "配乐", "背景乐", "BGM"),
    "music_biz": ("是否商用音乐", "商用音乐", "音乐商用", "是否已获商用授权", "音乐版权", "商用授权"),
    "qr": ("是否含二维码", "二维码", "含二维码", "有无二维码"),
    "contact": ("是否含联系方式", "联系方式", "含联系方式", "有无联系方式", "留联系方式"),
    "abs": ("是否含绝对化用语", "绝对化用语", "绝对化", "广告法绝对化用语", "是否绝对化"),
}
ORDER = ["vid", "title", "dur", "cover", "sub", "script", "bgm", "music_biz", "qr", "contact", "abs"]
NAME = {
    "vid": "视频号", "title": "标题", "dur": "时长秒", "cover": "封面文字", "sub": "字幕字数",
    "script": "口播文案", "bgm": "背景音乐", "music_biz": "是否商用音乐", "qr": "是否含二维码",
    "contact": "是否含联系方式", "abs": "是否含绝对化用语",
}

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
    if "dur" not in cols:
        return -1
    if not any(k in cols for k in ("vid", "title", "script", "cover", "sub")):
        return -1
    return (len(cols) * 2 + (2 if "script" in cols else 0) + (2 if "title" in cols else 0)
            + (2 if "vid" in cols else 0) + (1 if "sub" in cols else 0) + (1 if "cover" in cols else 0))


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
    """数字、'60秒'、'1分20秒'、'01:20' 都认；空返回 None，认不出抛 ValueError"""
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
    m = re.fullmatch(r"(?:(\d+(?:\.\d+)?)分)?(?:(\d+(?:\.\d+)?)秒?)?(?:s|S|sec)?", s)
    if m and (m.group(1) or m.group(2)):
        return Decimal(m.group(1) or "0") * 60 + Decimal(m.group(2) or "0")
    m = re.fullmatch(r"(-?\d+(?:\.\d+)?)(?:秒|s|S)?", s)
    if m:
        return Decimal(m.group(1))
    try:
        return Decimal(s.replace(",", ""))
    except (InvalidOperation, ValueError):
        raise ValueError(f"认不出数字：{v}")


def parse_yes(v):
    if v is None or isinstance(v, bool):
        return v
    s = norm(v)
    if not s:
        return None
    if s in YES or s.startswith(("是", "有", "含", "已")):
        return True
    if s in NO or s.startswith(("否", "无", "不", "没", "未")):
        return False
    return None


def count_chars(s):
    """去掉空格和标点后的字符数；中文、字母、数字、符号都算 1 个"""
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

        if all(str(cell(k) or "").strip() == "" for k in ("vid", "title", "dur", "script", "cover", "sub")):
            continue
        dur = None
        try:
            dur = parse_num(cell("dur"))
        except ValueError:
            dur = "bad"
        sub = None
        try:
            sub = parse_num(cell("sub"))
        except ValueError:
            sub = "bad"
        out.append({
            "row": i + 1,
            "vid": str(cell("vid") or "").strip(),
            "title": str(cell("title") or "").strip(),
            "dur": dur,
            "cover": str(cell("cover") or "").strip(),
            "sub": sub,
            "script": str(cell("script") or "").strip(),
            "bgm": str(cell("bgm") or "").strip(),
            "music_biz": parse_yes(cell("music_biz")),
            "qr": parse_yes(cell("qr")),
            "contact": parse_yes(cell("contact")),
            "abs": parse_yes(cell("abs")),
        })
    return out


# ---------- 计算 ----------

KIND_ORDER = ("时长为 0 或负", "时长超限", "标题为空", "标题过长", "封面文字过长",
              "语速越界", "语速无法计算", "字幕不匹配", "违禁词", "二维码导流",
              "联系方式导流", "绝对化用语", "非商用音乐", "字幕字数未填")

KIND_FIX = {
    "时长为 0 或负": "按真实成片时长填秒数；0 或负数多半是没填",
    "时长超限": "删掉开场铺垫或砍进上限内，也可以拆成上下两条",
    "标题为空": "补一句能说清看点的标题，带上具体结果或数字",
    "标题过长": "删修饰词，把对象和结果留在前 15 个字",
    "封面文字过长": "封面只留 4–8 个字的钩子，大字两行以内",
    "语速越界": "偏慢就删口水话、加快剪辑；偏快就减字或放慢，别让字幕追不上",
    "语速无法计算": "时长和口播文案都要填，才能算语速",
    "字幕不匹配": "字幕按口播逐句对，删掉字幕里多出来的字或补上漏掉的",
    "违禁词": "按词表改掉，见每条后面的类别说明",
    "二维码导流": "把二维码从画面里拿掉，引导走平台主页或店铺",
    "联系方式导流": "删掉电话、微信号，用平台私信承接",
    "绝对化用语": "把「最」「第一」「绝对」换成具体参数或使用体验",
    "非商用音乐": "换成已购授权的音乐，或改用平台曲库，保留授权凭证",
    "字幕字数未填": "填上字幕总字数，才能核对字幕和语速是否一致",
}


def fmt0(x):
    if x is None:
        return "—"
    v = float(x)
    return str(int(v)) if abs(v - round(v)) < 1e-9 else f"{v:.1f}"


def fmt2(x):
    return "—" if x is None else f"{float(x):.2f}"


def analyze(items, cfg):
    problems = []
    audits = []
    for it in items:
        row = it["row"]
        vid = it["vid"] or f"第 {row} 行"
        row_problems = []

        def add(kind, level, what, fix=None):
            row_problems.append({"row": row, "vid": vid, "kind": kind, "level": level,
                                 "what": what, "fix": fix or KIND_FIX[kind]})

        dur = it["dur"]
        if dur == "bad":
            add("语速无法计算", "✘", "时长写的不像数字，算不了语速和时长上限", "时长只填秒数，比如 45 或 45.5")
            dur = None
        elif dur is None:
            add("语速无法计算", "⚠", "时长没填，算不了语速和时长上限")
        elif dur <= 0:
            add("时长为 0 或负", "✘", f"时长 {fmt0(dur)} 秒，不能是 0 或负数")
            add("语速无法计算", "⚠", f"时长 {fmt0(dur)} 秒，算不了语速", "按真实成片时长填秒数")
        elif dur > cfg["max_sec"]:
            add("时长超限", "⚠",
                f"时长 {fmt0(dur)} 秒，超过{cfg['plat_name']}上限 {fmt0(cfg['max_sec'])} 秒"
                f"（多 {fmt0(dur - cfg['max_sec'])} 秒）")

        # 标题
        title = it["title"]
        tlen = count_chars(title)
        if not title:
            add("标题为空", "✘", "标题是空的")
        elif tlen > cfg["title_max"]:
            add("标题过长", "⚠", f"标题 {tlen} 字，超过 {cfg['title_max']} 字")

        # 封面文字
        cover = it["cover"]
        clen = count_chars(cover)
        if cover and clen > cfg["cover_max"]:
            add("封面文字过长", "⚠", f"封面文字 {clen} 字，超过 {cfg['cover_max']} 字")

        # 语速
        mc = count_chars(it["script"])
        rate = None
        rate_note = "—"
        if dur is not None and dur > 0:
            if mc == 0:
                add("语速无法计算", "⚠", "口播文案是空的，算不了语速")
                rate_note = "口播为空"
            else:
                rate = mc / dur
                if rate < RATE_SLOW:
                    add("语速越界", "⚠", f"语速 {fmt2(rate)} 字/秒（{mc} 字 ÷ {fmt0(dur)} 秒），"
                                        f"低于 3，念起来拖")
                    rate_note = "偏慢"
                elif rate > RATE_FAST:
                    add("语速越界", "⚠", f"语速 {fmt2(rate)} 字/秒（{mc} 字 ÷ {fmt0(dur)} 秒），"
                                        f"高于 8，观众跟不上")
                    rate_note = "偏快"
                elif rate < RATE_OK_LO:
                    rate_note = "略慢"
                elif rate > RATE_OK_HI:
                    rate_note = "略快"
                else:
                    rate_note = "正常"

        # 字幕
        sub = it["sub"]
        sub_rate = None
        sub_note = "—"
        if sub == "bad":
            add("字幕字数未填", "⚠", "字幕字数写的不像数字，没法和口播对上")
            sub = None
        elif sub is None:
            add("字幕字数未填", "·", "字幕字数没填，没法和口播语速核对")
        elif dur is not None and dur > 0:
            sub_rate = sub / dur
            if rate is not None and rate > 0:
                diff = abs(sub_rate - rate) / rate
                if diff > SUB_TOL:
                    sub_note = f"差 {fmt2(diff * 100)}%"
                    add("字幕不匹配", "⚠",
                        f"字幕 {fmt0(sub)} 字 ÷ {fmt0(dur)} 秒 = {fmt2(sub_rate)} 字/秒，"
                        f"口播 {fmt2(rate)} 字/秒，差 {fmt2(diff * 100)}%（超过 20%）")
                else:
                    sub_note = "一致"
            else:
                sub_note = "口播算不了"

        # 违禁词
        hits = []
        for field, text in (("标题", title), ("封面文字", cover), ("口播文案", it["script"])):
            for cat, words in BAD_WORDS.items():
                pool = tuple(words) + (tuple(cfg["extra"]) if cat == "极限词" else ())
                found = find_words(text, pool)
                if found:
                    hits.append((field, cat, found))
        hit_names = []
        for field, cat, found in hits:
            hit_names.extend(found)
            add("违禁词", BAD_LEVEL[cat],
                f"{field}命中{cat}：「{'、'.join(found)}」", BAD_FIX[cat])
        # 三态标记
        if it["qr"] is True:
            add("二维码导流", "⚠", "画面里有二维码，平台判站外导流")
        if it["contact"] is True:
            add("联系方式导流", "⚠", "画面或文案里有电话、微信号等联系方式")
        if it["abs"] is True:
            add("绝对化用语", "✘", "标注含绝对化用语，广告法红线")
        if it["music_biz"] is False and it["bgm"]:
            add("非商用音乐", "⚠", f"背景音乐「{it['bgm']}」没标商用授权")
        elif it["music_biz"] is None and it["bgm"]:
            add("非商用音乐", "·", f"背景音乐「{it['bgm']}」没说是否商用，发布前确认授权")

        levels = {p["level"] for p in row_problems}
        verdict = "不通过" if "✘" in levels else ("需整改" if "⚠" in levels else "通过")

        audits.append({
            "row": row, "vid": vid, "title": title, "tlen": tlen, "dur": dur if dur != "bad" else None,
            "cover": cover, "clen": clen, "mc": mc, "rate": rate, "rate_note": rate_note,
            "sub": sub if sub != "bad" else None, "sub_rate": sub_rate, "sub_note": sub_note,
            "hits": "、".join(dict.fromkeys(hit_names)) or "—",
            "qr": it["qr"], "contact": it["contact"], "abs": it["abs"],
            "music_biz": it["music_biz"], "bgm": it["bgm"],
            "n_problem": len(row_problems), "verdict": verdict,
        })
        problems.extend(row_problems)

    total = len(audits)
    by_verdict = {v: sum(1 for a in audits if a["verdict"] == v) for v in ("通过", "需整改", "不通过")}
    durs = [a["dur"] for a in audits if a["dur"] is not None and a["dur"] > 0]
    rates = [a["rate"] for a in audits if a["rate"] is not None]
    return {
        "items": audits,
        "problems": problems,
        "total": total,
        "by_verdict": by_verdict,
        "avg_dur": (sum(durs) / len(durs)) if durs else None,
        "avg_rate": (sum(rates) / len(rates)) if rates else None,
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


def yn(v):
    return "是" if v is True else ("否" if v is False else "—")


def print_report(res, cfg, meta):
    print(f"读表：{meta['file']}（工作表「{meta['sheet']}」）")
    print("认出 " + str(len(meta["cols"])) + " 列：" + "、".join(NAME[r] for r in ORDER if r in meta["cols"]))
    print(f"平台：{cfg['plat_name']}，时长上限 {fmt0(cfg['max_sec'])} 秒"
          + ("（--max-sec 指定）" if cfg["max_custom"] else "")
          + f"；标题 ≤{cfg['title_max']} 字、封面 ≤{cfg['cover_max']} 字；"
            "语速 4–6 字/秒正常，<3 或 >8 提醒")
    bv = res["by_verdict"]
    bad = sum(1 for p in res["problems"] if p["level"] == "✘")
    warn = sum(1 for p in res["problems"] if p["level"] == "⚠")
    info = sum(1 for p in res["problems"] if p["level"] == "·")
    print(f"共 {res['total']} 条视频：通过 {bv['通过']}、需整改 {bv['需整改']}、不通过 {bv['不通过']}；"
          f"问题 {len(res['problems'])} 条（✘ {bad}、⚠ {warn}、· {info}）")
    if res["avg_dur"] is not None:
        print(f"平均时长 {float(res['avg_dur']):.1f} 秒，平均语速 "
              + (f"{float(res['avg_rate']):.2f} 字/秒" if res["avg_rate"] is not None else "算不了"))

    print("\n一、问题类型")
    rows = []
    for k in KIND_ORDER:
        ps = res["by_kind"][k]
        if not ps:
            continue
        rows.append([k, sum(1 for p in ps if p["level"] == "✘"),
                     sum(1 for p in ps if p["level"] == "⚠"),
                     sum(1 for p in ps if p["level"] == "·"), len(ps)])
    if rows:
        print_table(["问题类型", "✘", "⚠", "·", "合计"], rows)
    else:
        print("  没发现问题。")

    print("\n二、逐条结论")
    rows = []
    for a in res["items"][:15]:
        rows.append([a["vid"], a["title"][:16] or "（空）", fmt0(a["dur"]), fmt2(a["rate"]),
                     a["rate_note"], a["n_problem"], a["verdict"]])
    if rows:
        print_table(["视频号", "标题", "时长", "语速", "语速判断", "问题数", "结论"], rows)
    if len(res["items"]) > 15:
        print(f"  （还有 {len(res['items']) - 15} 条，见「审核表」）")

    if res["problems"]:
        print("\n三、要改的（✘ 必须改、⚠ 留意）")
        shown = 0
        for p in res["problems"]:
            if p["level"] == "·":
                continue
            print(f"  {p['level']} 第 {p['row']} 行 {p['vid']}　{p['what']}")
            shown += 1
            if shown >= 12:
                break
        left = sum(1 for p in res["problems"] if p["level"] != "·") - shown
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


def build_audit(out, res, cfg, meta):
    from openpyxl import Workbook
    s = _styles()
    fill_of = {"通过": s["green"], "需整改": s["yellow"], "不通过": s["red"]}
    head = ["视频号", "标题", "标题字数", "时长(秒)", "上限(秒)", "时长结论", "封面文字", "封面字数",
            "口播字数", "语速(字/秒)", "语速", "字幕字数", "字幕语速", "字幕", "违禁词",
            "二维码", "联系方式", "绝对化", "商用音乐", "背景音乐", "问题数", "审核结论"]
    rows = []
    for a in res["items"]:
        if a["dur"] is None:
            dur_note = "算不了"
        elif a["dur"] <= 0:
            dur_note = "异常"
        elif a["dur"] > cfg["max_sec"]:
            dur_note = "超限"
        else:
            dur_note = "正常"
        rows.append(([a["vid"], a["title"], a["tlen"], fmt0(a["dur"]), fmt0(cfg["max_sec"]), dur_note,
                      a["cover"], a["clen"], a["mc"], fmt2(a["rate"]), a["rate_note"],
                      fmt0(a["sub"]), fmt2(a["sub_rate"]), a["sub_note"], a["hits"],
                      yn(a["qr"]), yn(a["contact"]), yn(a["abs"]), yn(a["music_biz"]),
                      a["bgm"], a["n_problem"], a["verdict"]], fill_of[a["verdict"]]))
    wb = Workbook()
    note = (f"数据来源：{meta['file']}（工作表「{meta['sheet']}」）；平台 {cfg['plat_name']}，"
            f"时长上限 {fmt0(cfg['max_sec'])} 秒；{DISCLAIM}")
    sheet(wb, "审核表", "短视频发布前审核表", note, head, rows,
          [12, 30, 8, 9, 8, 8, 18, 8, 8, 10, 8, 8, 9, 8, 20, 7, 8, 7, 8, 16, 7, 9], s, first=True)

    s2 = _styles()
    ws = wb.create_sheet("口径")
    lines = [
        ("平台时长上限", "抖音 60 秒、小红书 90 秒、视频号 60 秒；--max-sec 可以覆盖"),
        ("标题字数", f"≤{cfg['title_max']} 字，超了标 ⚠"),
        ("封面文字", f"≤{cfg['cover_max']} 字，超了标 ⚠；空着不报"),
        ("语速", "口播字数 ÷ 时长；4–6 字/秒正常，3–4 略慢、6–8 略快，<3 或 >8 标 ⚠"),
        ("字数怎么数", "去掉空格和标点后的字符数，中英文、数字都算 1 个"),
        ("字幕核对", "字幕字数 ÷ 时长 = 字幕语速；和口播语速差超过 20% 标 ⚠"),
        ("违禁词", "极限词、医疗功效标 ✘；诱导互动、站外导流标 ⚠；--words 可以追加"),
        ("二维码/联系方式", "填「是」标 ⚠，平台判站外导流；绝对化用语填「是」标 ✘"),
        ("商用音乐", "填「否」且填了背景音乐标 ⚠；没填标 ·，发布前确认授权"),
        ("审核结论", "有一条 ✘ = 不通过；没有 ✘ 但有 ⚠ = 需整改；都没有 = 通过"),
    ]
    ws["A1"] = "口径说明"
    ws["A1"].font = s2["Font"](bold=True, size=13)
    for i, (k, v) in enumerate(lines, 3):
        ws.cell(i, 1, k).font = s2["Font"](bold=True)
        ws.cell(i, 1).alignment = s2["left"]
        ws.cell(i, 2, v).alignment = s2["left"]
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 82
    wb.save(str(out))


def build_issues(out, res, cfg, meta):
    from openpyxl import Workbook
    s = _styles()
    head = ["序号", "行号", "视频号", "问题类型", "等级", "说明", "建议改法"]
    fill_of = {"✘": s["red"], "⚠": s["yellow"], "·": s["grey"]}
    rows = []
    for i, p in enumerate(res["problems"], 1):
        rows.append(([i, p["row"], p["vid"], p["kind"], p["level"], p["what"], p["fix"]],
                     fill_of[p["level"]]))
    wb = Workbook()
    note = f"数据来源：{meta['file']}；行号是原表里的行号，从 1 数。✘ 必须改、⚠ 留意、· 看一眼。"
    sheet(wb, "问题清单", "问题清单", note, head, rows, [6, 7, 14, 14, 6, 58, 52], s, first=True)

    s2 = _styles()
    ws = wb.create_sheet("统计")
    ws["A1"] = "按类型统计"
    ws["A1"].font = s2["Font"](bold=True, size=12)
    heads = ["问题类型", "✘", "⚠", "·", "合计"]
    for j, h in enumerate(heads, 1):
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
        vals = [k, sum(1 for p in ps if p["level"] == "✘"),
                sum(1 for p in ps if p["level"] == "⚠"),
                sum(1 for p in ps if p["level"] == "·"), len(ps)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = s2["box"]
        r += 1
    vals = ["合计", sum(1 for p in res["problems"] if p["level"] == "✘"),
            sum(1 for p in res["problems"] if p["level"] == "⚠"),
            sum(1 for p in res["problems"] if p["level"] == "·"), len(res["problems"])]
    for j, v in enumerate(vals, 1):
        c = ws.cell(r, j, v)
        c.font = s2["Font"](bold=True)
        c.border = s2["box"]
    for j, w in enumerate([18, 7, 7, 7, 8], 1):
        ws.column_dimensions[chr(64 + j)].width = w
    wb.save(str(out))


def build_summary(out, res, cfg, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    s = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "汇总"
    ws["A1"] = "短视频发布前审核·汇总"
    ws["A1"].font = s["Font"](bold=True, size=14)
    ws["A2"] = f"数据来源：{meta['file']}（工作表「{meta['sheet']}」）"
    ws["A2"].font = s["Font"](size=9, color="666666")
    ws.merge_cells("A2:D2")
    bv = res["by_verdict"]
    stats = [
        ("视频总数", res["total"], "读进来的行数"),
        ("通过", bv["通过"], "没有 ✘、没有 ⚠"),
        ("需整改", bv["需整改"], "只有 ⚠"),
        ("不通过", bv["不通过"], "至少一条 ✘"),
        ("问题总数", len(res["problems"]), "✘ + ⚠ + ·"),
        ("其中 ✘", sum(1 for p in res["problems"] if p["level"] == "✘"), "必须改"),
        ("其中 ⚠", sum(1 for p in res["problems"] if p["level"] == "⚠"), "留意"),
        ("其中 ·", sum(1 for p in res["problems"] if p["level"] == "·"), "看一眼"),
        ("平台", cfg["plat_name"], f"时长上限 {fmt0(cfg['max_sec'])} 秒"),
        ("平均时长", f"{float(res['avg_dur']):.1f} 秒" if res["avg_dur"] is not None else "—",
         "只算时长为正的视频"),
        ("平均语速", f"{float(res['avg_rate']):.2f} 字/秒" if res["avg_rate"] is not None else "—",
         "只算能算出语速的视频"),
        ("时长超限", len(res["by_kind"]["时长超限"]), f"超过 {fmt0(cfg['max_sec'])} 秒"),
        ("空标题", len(res["by_kind"]["标题为空"]), "标题是空的"),
        ("违禁词", len(res["by_kind"]["违禁词"]), "极限词、医疗功效、诱导互动、站外导流"),
    ]
    heads = ["指标", "数值", "说明"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(4, j, h)
        c.font = s["Font"](bold=True)
        c.fill = s["head"]
        c.border = s["box"]
        c.alignment = s["center"]
    r = 5
    for k, v, note2 in stats:
        for j, val in enumerate([k, v, note2], 1):
            c = ws.cell(r, j, val)
            c.border = s["box"]
            if j == 1:
                c.font = s["Font"](bold=True)
        r += 1

    r += 1
    ws.cell(r, 1, "问题类型分布").font = s["Font"](bold=True, size=12)
    r += 1
    for j, h in enumerate(["问题类型", "条数", "占全部问题"], 1):
        c = ws.cell(r, j, h)
        c.font = s["Font"](bold=True)
        c.fill = s["head"]
        c.border = s["box"]
    r += 1
    n = max(len(res["problems"]), 1)
    for k in KIND_ORDER:
        ps = res["by_kind"][k]
        if not ps:
            continue
        for j, v in enumerate([k, len(ps), f"{len(ps) / n * 100:.0f}%"], 1):
            ws.cell(r, j, v).border = s["box"]
        r += 1

    r += 2
    ws.cell(r, 1, "口径").font = s["Font"](bold=True, size=12)
    r += 1
    for line in (DISCLAIM,
                 "时长上限、标题字数、封面字数是常见建议值，不是平台承诺；发布前以发布页提示为准。",
                 "违禁词只查内置词表和 --words 追加的词，不保证覆盖平台全部规则。",
                 "审核通过不代表内容合规：资质、授权、肖像权、未成年人出镜要单独确认。"):
        c = ws.cell(r, 1, line)
        c.font = s["Font"](size=9, color="666666")
        c.alignment = s["left"]
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        r += 1
    for j, w in enumerate([16, 12, 60], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


# ---------- 命令 ----------

def load_book(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, getattr(a, "sheet", None))
    if getattr(a, "sheet", None):
        name, rows = sheets[0]
        hrow, cols, sc = find_header(rows)
        if hrow is None:
            raise hk.UserError(f"「{name}」里没找到表头：至少要有时长列，标题、口播文案、封面文字、视频号里有一列")
        return f, name, rows, hrow, cols
    best = (-1, None, None, None)
    for nm, rows in sheets:
        hrow, cols, sc = find_header(rows)
        if sc > best[0]:
            best = (sc, nm, rows, (hrow, cols))
    if best[0] < 0:
        raise hk.UserError("没找到视频清单：表头里要有「时长秒」或「时长」，标题、口播文案、封面文字、视频号里再有一列")
    return f, best[1], best[2], best[3][0], best[3][1]


def resolve_platform(name):
    key = PLAT_ALIAS.get(str(name or "").strip().lower()) or PLAT_ALIAS.get(str(name or "").strip())
    if not key:
        raise hk.UserError(f"不认识的平台：{name}；写 douyin、xhs、shipinhao，或者 抖音、小红书、视频号")
    return key


def load_extra(spec):
    if not spec:
        return []
    p = Path(spec).expanduser()
    if p.is_file():
        return [w.strip() for w in hk.read_text(p).splitlines() if w.strip()]
    return [w for w in re.split(r"[,，、;；\s]+", spec) if w.strip()]


def make_cfg(a):
    key = resolve_platform(a.platform)
    plat_name, default_max = PLATFORMS[key]
    custom = a.max_sec is not None
    if custom:
        try:
            max_sec = Decimal(str(a.max_sec))
        except (InvalidOperation, ValueError):
            raise hk.UserError(f"--max-sec 要写数字（秒）：{a.max_sec}")
        if max_sec <= 0:
            raise hk.UserError("--max-sec 要大于 0")
    else:
        max_sec = default_max
    try:
        title_max = int(a.title_max)
        cover_max = int(a.cover_max)
    except (TypeError, ValueError):
        raise hk.UserError("--title-max、--cover-max 要写整数")
    if title_max <= 0 or cover_max <= 0:
        raise hk.UserError("--title-max、--cover-max 要大于 0")
    return {"plat_key": key, "plat_name": plat_name, "max_sec": max_sec, "max_custom": custom,
            "title_max": title_max, "cover_max": cover_max, "extra": load_extra(a.words)}


def run_file(a, write):
    cfg = make_cfg(a)
    f, sheet_name, rows, hrow, cols = load_book(a)
    items = parse_rows(rows, hrow, cols)
    if not items:
        raise hk.UserError(f"「{sheet_name}」里只有表头，没有视频记录；先跑 sample 看看表该怎么填")
    res = analyze(items, cfg)
    meta = {"file": f.name, "sheet": sheet_name, "cols": cols}
    print_report(res, cfg, meta)
    if not write:
        print("\n（体检模式：只列问题，不出文件；去掉 --dry-run 就出三份表）")
        return 0

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls1 = hk.new_path(out_dir / "审核表.xlsx")
    xls2 = hk.new_path(out_dir / "问题清单.xlsx")
    xls3 = hk.new_path(out_dir / "汇总.xlsx")
    build_audit(xls1, res, cfg, meta)
    build_issues(xls2, res, cfg, meta)
    build_summary(xls3, res, cfg, meta)
    print("\n已生成：")
    print(f"  {xls1}")
    print("    审核表（逐条：字数、时长、语速、字幕、违禁词、三态标记、结论）")
    print(f"  {xls2}")
    print("    问题清单（行号 + 类型 + 等级 + 怎么改）+ 按类型统计")
    print(f"  {xls3}")
    print("    汇总（通过/需整改/不通过、问题分布、口径）")
    print("\n改过清单之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def check_file(a):
    if not a.file:
        return self_test()
    return run_file(a, write=not a.dry_run)


def self_test():
    print("内置例子自检（短视频发布前审核）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    base = {"vid": "测试", "title": "测试标题", "dur": Decimal("50"), "cover": "封面",
            "sub": Decimal("200"), "script": "测试文案" * 50, "bgm": "轻音乐",
            "music_biz": True, "qr": False, "contact": False, "abs": False}
    cfg = {"plat_key": "douyin", "plat_name": "抖音", "max_sec": Decimal("60"), "max_custom": False,
           "title_max": 30, "cover_max": 12, "extra": []}

    def run(**kw):
        it = dict(base)
        it.update(kw)
        it["row"] = 4
        return analyze([it], cfg)

    def kinds(r):
        return [p["kind"] for p in r["problems"]]

    print("\n例子 1：字数怎么数")
    ok(count_chars("你好，世界！") == 4, f"「你好，世界！」→ {count_chars('你好，世界！')} 字（应 4）")
    ok(count_chars("3 个数字") == 4, f"「3 个数字」→ {count_chars('3 个数字')} 字（空格不算，应 4）")

    print("\n例子 2：语速 200 字 ÷ 50 秒 = 4.00，正常")
    r = run()
    ok(r["items"][0]["rate"] == Decimal("4"), f"语速 {fmt2(r['items'][0]['rate'])}（应 4.00）")
    ok(r["items"][0]["verdict"] == "通过", "结论 通过")
    ok(not r["problems"], f"没有问题（实际 {kinds(r)}）")

    print("\n例子 3：语速越界（<3 或 >8）")
    r = run(dur=Decimal("40"), script="一" * 100, sub=Decimal("100"))
    ok(any(p["kind"] == "语速越界" and "低于 3" in p["what"] for p in r["problems"]),
       f"100 字 ÷ 40 秒 = 2.50 → ⚠ 偏慢（{fmt2(r['items'][0]['rate'])}）")
    r = run(dur=Decimal("30"), script="一" * 300, sub=Decimal("300"))
    ok(any(p["kind"] == "语速越界" and "高于 8" in p["what"] for p in r["problems"]),
       f"300 字 ÷ 30 秒 = 10.00 → ⚠ 偏快（{fmt2(r['items'][0]['rate'])}）")
    r = run(dur=Decimal("40"), script="一" * 120, sub=Decimal("120"))
    ok("语速越界" not in kinds(r) and r["items"][0]["rate_note"] == "略慢",
       "120 字 ÷ 40 秒 = 3.00 不报 ⚠，只标略慢")
    r = run(dur=Decimal("30"), script="一" * 240, sub=Decimal("240"))
    ok("语速越界" not in kinds(r) and r["items"][0]["rate_note"] == "略快",
       "240 字 ÷ 30 秒 = 8.00 不报 ⚠，只标略快")

    print("\n例子 4：字幕和口播差多少")
    r = run(sub=Decimal("250"))
    ok(any(p["kind"] == "字幕不匹配" for p in r["problems"]),
       "口播 4.00、字幕 250 ÷ 50 = 5.00，差 25% → ⚠")
    r = run(sub=Decimal("240"))
    ok("字幕不匹配" not in kinds(r), "字幕 240 ÷ 50 = 4.80，差正好 20% → 不报（要超过 20%）")

    print("\n例子 5：时长上限")
    r = run(dur=Decimal("60"))
    ok("时长超限" not in kinds(r), "60 秒不超（上限 60）")
    r = run(dur=Decimal("61"))
    ok(any(p["kind"] == "时长超限" for p in r["problems"]), "61 秒 → ⚠ 超限 1 秒")
    r = run(dur=Decimal("0"))
    ok(any(p["kind"] == "时长为 0 或负" for p in r["problems"]), "0 秒 → ✘")
    ok(any(p["kind"] == "语速无法计算" for p in r["problems"]), "0 秒也算不了语速")
    r = run(dur=Decimal("-5"))
    ok(any(p["kind"] == "时长为 0 或负" for p in r["problems"]), "-5 秒 → ✘")
    r = run(dur=Decimal("75"))
    cfg2 = dict(cfg, plat_key="xhs", plat_name="小红书", max_sec=Decimal("90"))
    it = dict(base, dur=Decimal("75"), row=4)
    ok("时长超限" in kinds(analyze([it], cfg)), "75 秒在抖音（上限 60）超限")
    ok("时长超限" not in kinds(analyze([it], cfg2)), "同样的 75 秒在小红书（上限 90）不超")

    print("\n例子 6：标题和封面字数")
    r = run(title="标" * 30)
    ok("标题过长" not in kinds(r), "标题 30 字不超")
    r = run(title="标" * 31)
    ok(any(p["kind"] == "标题过长" for p in r["problems"]), "标题 31 字 → ⚠")
    r = run(title="")
    ok(any(p["kind"] == "标题为空" and p["level"] == "✘" for p in r["problems"]), "空标题 → ✘")
    r = run(cover="封" * 12)
    ok("封面文字过长" not in kinds(r), "封面 12 字不超")
    r = run(cover="封" * 13)
    ok(any(p["kind"] == "封面文字过长" for p in r["problems"]), "封面 13 字 → ⚠")

    print("\n例子 7：违禁词四类")
    r = run(title="全网最低价", sub=Decimal("200"))
    ok(any(p["kind"] == "违禁词" and p["level"] == "✘" and "极限词" in p["what"] for p in r["problems"]),
       "「全网最低价」→ ✘ 极限词")
    r = run(script="坚持一个月根治失眠", sub=Decimal("200"), dur=Decimal("50"))
    ok(any(p["kind"] == "违禁词" and "医疗功效" in p["what"] for p in r["problems"]),
       "「根治失眠」→ ✘ 医疗功效")
    r = run(script="想要的话评论区扣1", sub=Decimal("200"))
    ok(any(p["kind"] == "违禁词" and p["level"] == "⚠" and "诱导互动" in p["what"]
           for p in r["problems"]), "「评论区扣1」→ ⚠ 诱导互动")
    r = run(script="想学的加微信", sub=Decimal("200"))
    ok(any(p["kind"] == "违禁词" and "站外导流" in p["what"] for p in r["problems"]),
       "「加微信」→ ⚠ 站外导流")
    cfg3 = dict(cfg, extra=["清仓甩卖"])
    it = dict(base, script="清仓甩卖最后一天", row=4)
    ok(any("清仓甩卖" in p["what"] for p in analyze([it], cfg3)["problems"]),
       "--words 追加的「清仓甩卖」也能扫到")

    print("\n例子 8：二维码、联系方式、绝对化、商用音乐")
    r = run(qr=True)
    ok(any(p["kind"] == "二维码导流" and p["level"] == "⚠" for p in r["problems"]), "二维码=是 → ⚠")
    r = run(contact=True)
    ok(any(p["kind"] == "联系方式导流" for p in r["problems"]), "联系方式=是 → ⚠")
    r = run(abs=True)
    ok(any(p["kind"] == "绝对化用语" and p["level"] == "✘" for p in r["problems"]), "绝对化=是 → ✘")
    ok(r["items"][0]["verdict"] == "不通过", "有 ✘ 时结论 不通过")
    r = run(music_biz=False, bgm="某流行歌")
    ok(any(p["kind"] == "非商用音乐" for p in r["problems"]), "商用音乐=否 且填了 BGM → ⚠")
    r = run(music_biz=False, bgm="")
    ok("非商用音乐" not in kinds(r), "商用音乐=否 但没填 BGM → 不报")

    print("\n例子 9：汇总计数")
    items = [dict(base, row=4, vid="A"),
             dict(base, row=5, vid="B", qr=True),
             dict(base, row=6, vid="C", abs=True)]
    r = analyze(items, cfg)
    ok(r["total"] == 3 and r["by_verdict"] == {"通过": 1, "需整改": 1, "不通过": 1},
       f"3 条 → 通过 1、需整改 1、不通过 1（实际 {r['by_verdict']}）")

    print("\n例子 10：时长怎么读")
    ok(parse_num("60秒") == 60, "「60秒」→ 60")
    ok(parse_num("01:20") == 80, "「01:20」→ 80")
    ok(parse_num("1分20秒") == 80, "「1分20秒」→ 80")
    ok(parse_num("") is None, "空 → 认不出，按没填处理")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：字数、语速（含 3 和 8 边界）、字幕 20% 容差、时长上限、标题封面字数、"
          "四类违禁词、三态标记、商用音乐、汇总计数、时长解析都对。")
    return 0


SAMPLE_ROWS = [
    # (视频号, 标题, 时长, 封面文字, 字幕字数, 口播文案, 背景音乐, 商用, 二维码, 联系方式, 绝对化)
    ("视频1", "3 步搞定信用卡账单", 30, "账单别再拖", 131,
     "每个月账单出来的时候先别急着还，先看三个地方。第一看账单日和还款日差几天，"
     "把大额消费挪到账单日之后。第二看有没有分期手续费，分期的年化往往比你想的高。"
     "第三看自动还款绑的是哪张卡，余额够不够。三步做完，再决定这个月还多少。"
     "钱要花在能看见的地方，账单也要看得懂。记住这三个地方，下个月就不慌了。", "轻音乐（已购授权）", "是", "否", "否", "否"),
    ("视频2", "租房避坑指南：签合同前一定要问清楚这8个问题，少踩90%的坑不然押金打水漂",
     61, "签合同前先看这条", 260,
     "租房签合同之前，这八个问题一定要问清楚。第一，押金什么时候退，写不写进合同。"
     "第二，水电燃气怎么算，有没有公摊。第三，能不能转租，转租要不要手续费。"
     "第四，家电坏了谁修，多久上门。第五，物业费谁交。第六，能不能养宠物。"
     "第七，提前退租怎么赔。第八，房东是不是产权人，房产证看一眼。"
     "这八个问题问完，再签字。很多人吃亏就吃亏在不好意思问。"
     "合同是保护自己的，不是走过场。把这条存下来，签之前对着问一遍。"
     "看房尽量白天去一次晚上再去一次，白天看采光通风，晚上看隔音和邻居吵不吵。"
     "中介费和保洁费谁出，也提前说清楚，别等到退租才扯皮。"
     "对了，合同里写清楚修东西的响应时间，坏了等一周谁受得了。押一付三还是押一付一，也提前谈。",
     "流行钢琴", "是", "否", "否", "否"),
    ("视频3", "", 26, "封面一句话", 115,
     "今天讲一个很多人忽略的小习惯。每天睡前花五分钟，把第二天要做的三件事写下来。"
     "写下来之后，第二天早上不用想先做什么，直接开始。坚持两周，你会发现拖延少了。"
     "这个方法不花钱，也不用下载任何软件，一张纸一支笔就够。"
     "如果你总是忙到很晚却不知道忙了什么，试试这个办法。", "轻音乐", "是", "否", "否", "否"),
    ("视频4", "0 秒测试片", 0, "", 0, "", "", "否", "否", "否", "否"),
    ("视频5", "慢节奏口播示例", 33, "慢一点", 66,
     "大家好，今天我们来聊一聊，关于生活里那些看起来很不起眼，其实很重要的小事情，"
     "比如说，早上起床以后，先喝一杯温水，然后再去吃早饭，这样对身体会更好一些。", "轻音乐", "是", "否", "否", "否"),
    ("视频6", "语速飞快的一条", 21, "快", 192,
     "今天这条信息量很大建议先收藏再看完第一件事是早上起来先列清单第二件事是把手机放远一点"
     "第三件事是先把最难的那件事做掉第四件事是中午留二十分钟闭眼休息第五件事是下午只开一次会"
     "第六件事是下班前把明天的三件事写好第七件事是晚上少刷短视频第八件事是睡前把手机充电放到客厅"
     "第九件事是每周留半天不安排任何事第十件事是每个月复盘一次自己的时间花在哪里了"
     "这十件事看着简单坚持一个月你会发现效率完全不一样", "鼓点", "是", "否", "否", "否"),
    ("视频7", "字幕和口播对不上", 33, "对齐", 165,
     "这条视频专门用来演示字幕和口播对不上的情况。口播说了一百多个字，字幕却多出来五十个字，"
     "观众看着字幕会觉得语速很奇怪。正常做法是字幕跟着口播逐句走，口播说几个字字幕就写几个字，"
     "不要为了好看往里加词。加词之后字幕跑得比声音快，观众就会出戏。"
     "所以剪完之后一定要对着听一遍，把多出来的字删掉。", "轻音乐", "是", "否", "否", "否"),
    ("视频8", "主页二维码引导", 23, "扫码", 104,
     "很多做内容的人喜欢在视频里放一个二维码，让观众扫码加好友。这个做法在大多数平台都算站外导流，"
     "轻则限流重则下架。正确做法是把引导放在平台内部，比如主页、店铺、私信自动回复。"
     "观众真的想找你，会自己点进主页。内容先把人留住，转化才有意义。", "轻音乐", "是", "是", "是", "否"),
    ("视频9", "全网最低价的咖啡", 13, "最好喝", 58,
     "我们家的咖啡绝对是全网最低价，用的也是最好的豆子，喝过的人都说好。"
     "今天下单还送杯子，数量有限先到先得。喜欢喝咖啡的朋友可以试试。", "轻音乐", "是", "否", "否", "是"),
    ("视频10", "无版权音乐说明", 19, "BGM 注意", 84,
     "这条视频用的是没有商用授权的流行歌，发布之前一定要换掉。想学剪辑的加微信，"
     "评论区扣1我把清单发你。背景音乐要么用平台曲库，要么自己买授权，别抱着侥幸心理。"
     "被投诉一次，前面做的内容全白费。", "某流行歌", "否", "否", "否", "否"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "视频清单.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "视频清单.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "视频清单"
    ws["A1"] = "视频清单（示例，标题、文案都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["视频号", "标题", "时长秒", "封面文字", "字幕字数", "口播文案", "背景音乐",
            "是否商用音乐", "是否含二维码", "是否含联系方式", "是否含绝对化用语"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_ROWS, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=(j == 6))
    for j, w in enumerate([10, 30, 8, 18, 8, 70, 16, 10, 11, 12, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "视频1：对照样本，131 字 ÷ 30 秒 = 4.37 字/秒，字幕 131 字，标题 9 字，都在范围内。",
        "视频2：时长 61 秒，超过抖音 60 秒上限；标题 34 字，超过 30 字。",
        "视频3：标题空着（✘）；其余正常。",
        "视频4：时长 0 秒、字幕 0、口播为空，语速算不了。",
        "视频5：66 字 ÷ 33 秒 = 2.00 字/秒，语速偏慢。",
        "视频6：192 字 ÷ 21 秒 = 9.14 字/秒，语速偏快。",
        "视频7：字幕 165 字 ÷ 33 秒 = 5.00，口播 3.97，差 26%。",
        "视频8：二维码=是、联系方式=是，标题和口播里也提到「二维码」，导流类问题一共四条。",
        "视频9：口播有「全网最低价」「绝对」「最好」，绝对化用语=是（✘）。",
        "视频10：商用音乐=否 但填了背景音乐；口播有「加微信」「扣1」。",
        "跑 check 视频清单.xlsx 看审核表、问题清单和汇总。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 86

    wb.save(str(out))
    print(f"已存：{out}（视频清单 10 条 + 说明）")
    print("故意留的：时长超限、标题过长、空标题、时长 0、语速偏慢/偏快、字幕不匹配、"
          "二维码和联系方式、绝对化用语、非商用音乐、违禁词。")
    print("\n接着跑：check 视频清单.xlsx　（出审核表、问题清单、汇总三份表）")
    print("　　　　check 视频清单.xlsx --dry-run　（只列问题，不出文件）")
    print("　　　　check 视频清单.xlsx --platform xhs　（按小红书 90 秒上限）")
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
    p = argparse.ArgumentParser(prog="dspn.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("check", help="不带文件时自检；带文件时审核并出三份 Excel（--dry-run 只列问题）")
    c.add_argument("file", nargs="?", help="视频清单（xlsx/csv）；不写就是内置例子自检")
    c.add_argument("--sheet", help="清单在 Excel 的第几张表")
    c.add_argument("--platform", default="douyin",
                   help="douyin/xhs/shipinhao 或 抖音/小红书/视频号，默认 douyin（60 秒）")
    c.add_argument("--max-sec", help="覆盖平台时长上限，单位秒")
    c.add_argument("--title-max", type=int, default=TITLE_MAX, help=f"标题字数上限，默认 {TITLE_MAX}")
    c.add_argument("--cover-max", type=int, default=COVER_MAX, help=f"封面文字上限，默认 {COVER_MAX}")
    c.add_argument("--words", help="追加违禁词，用逗号或顿号隔开；也可以给一个词表文件")
    c.add_argument("--dry-run", action="store_true", help="体检：只列问题，不出文件")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造示例：10 条视频，含超限、空标题、违禁词等问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"check": check_file, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
