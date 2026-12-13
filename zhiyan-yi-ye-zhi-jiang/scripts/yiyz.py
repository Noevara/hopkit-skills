"""一页纸说明：把公司、产品、客户、痛点、方案、优势、数据、案例、联系九栏，
按销售一页纸的模板顺序排成一张打印友好的一页纸（单文件 HTML + Markdown），
同时核对必填栏目、每栏字数、总字数、数据有没有单位、联系方式格式和夸大词。
出网页.html、一页纸.md、核对表.xlsx。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import html
import io
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

CANON = ["公司", "产品", "客户", "痛点", "方案", "优势", "数据", "案例", "联系"]
REQUIRED = ("公司", "产品", "客户", "痛点", "方案", "联系")
HEAD = ("公司", "产品", "客户")
BODY = ("痛点", "方案", "优势", "数据", "案例", "联系")
LABEL = {
    "公司": "公司", "产品": "产品与服务", "客户": "服务客户",
    "痛点": "客户痛点", "方案": "我们的方案", "优势": "为什么选我们",
    "数据": "关键数据", "案例": "客户案例", "联系": "联系我们",
}
ALIASES = {
    "公司": ("公司", "公司名称", "企业", "企业名称", "单位", "单位名称", "品牌", "品牌名",
             "我们", "公司简介"),
    "产品": ("产品", "产品名称", "服务", "产品/服务", "产品和服务", "业务", "主营", "主营产品",
             "产品线", "服务内容"),
    "客户": ("客户", "目标客户", "客户群", "目标用户", "面向客户", "服务对象", "客群",
             "客户画像", "适用客户"),
    "痛点": ("痛点", "客户痛点", "问题", "客户问题", "需求", "客户需求", "难点", "现状",
             "现状问题", "痛点问题"),
    "方案": ("方案", "解决方案", "我们的方案", "产品方案", "做法", "怎么解决", "解决方式",
             "解决思路", "方案要点"),
    "优势": ("优势", "差异化", "核心优势", "竞争力", "亮点", "卖点", "特色", "为什么选我们"),
    "数据": ("数据", "关键数据", "成果数据", "指标", "成绩", "效果数据", "量化成果",
             "数据成果", "业绩数据"),
    "案例": ("案例", "客户案例", "成功案例", "典型案例", "典型客户", "客户见证", "落地案例"),
    "联系": ("联系", "联系方式", "联系人", "电话", "联系信息", "怎么联系", "联络",
             "对接人"),
}
HDR_NAME = ("栏目", "项目", "板块", "要素", "名称", "项目名称", "分类")
HDR_TEXT = ("内容", "文字", "说明", "描述", "具体内容", "一句话", "详情")

COL_MAX = 60
TOTAL_MAX = 800

# 数字后面认的计量单位：金额、数量、比例、时间、面积都算
UNITS = ("%", "％", "‰", "个百分点", "万元", "亿元", "万", "亿", "千", "百", "个", "家",
         "名", "位", "人", "项", "次", "条", "年", "月", "周", "日", "天", "小时", "分钟", "秒",
         "倍", "台", "套", "辆", "张", "份", "笔", "批", "期", "届", "款", "种", "只",
         "件", "页", "行", "所", "户", "单", "吨", "公斤", "千克", "克", "斤", "升", "度",
         "元", "块", "平", "㎡", "℃", "分", "星", "级", "折", "米", "公里", "km", "kg",
         "ml", "mL", "L", "g", "GB", "MB", "TB", "cc", "pct", "x")
UNITS_SORTED = tuple(sorted(UNITS, key=len, reverse=True))

NUM_RE = re.compile(r"(?<![\d.])(\d+(?:\.\d+)?)(?![\d.])")
MOBILE_RE = re.compile(r"(?<!\d)(1[3-9]\d{9})(?!\d)")
LAND_RE = re.compile(r"(?<!\d)(0\d{2,3}[-\s]?\d{7,8}|400[-\s]?\d{3}[-\s]?\d{4}|"
                     r"800[-\s]?\d{6,7})(?!\d)")
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+")
DOMAIN_RE = re.compile(r"(?<![\w@.])(?:www\.)?[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*"
                       r"\.(?:com|cn|net|org|io|co|cc|top|vip|info)\b", re.I)
PLACEHOLDERS = ("待填", "待定", "待补", "请填", "xxx", "tbd", "暂无", "example",
                "test.", "示例", "000000", "######")

EXAG_WORDS = ("第一", "唯一", "顶级", "100%", "100％", "国家级", "世界级", "领先",
              "绝对", "完美", "极致", "史无前例", "绝无仅有", "填补空白", "包治",
              "稳赚", "最")


def norm(s):
    t = str(s or "").replace("　", " ").strip().lower()
    t = re.sub(r"\s+", "", t)
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return t.replace("：", "").replace(":", "")


def resolve(name):
    t = norm(name)
    if not t:
        return None
    for canon, al in ALIASES.items():
        for a in al:
            if t == norm(a):
                return canon
    for canon, al in ALIASES.items():
        for a in sorted(al, key=len, reverse=True):
            if norm(a) and norm(a) in t:
                return canon
    return None


def count_chars(s):
    return len(re.sub(r"\s+", "", str(s or "")))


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


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        hs = [norm(h) for h in r]
        name_i = text_i = None
        for j, h in enumerate(hs):
            if not h:
                continue
            if name_i is None and h in HDR_NAME:
                name_i = j
            if text_i is None and h in HDR_TEXT:
                text_i = j
        if name_i is None or text_i is None:
            continue
        sc = 10 + len([h for h in hs if h])
        if sc > best[0]:
            best = (sc, i, {"name": name_i, "text": text_i})
    return best[1], best[2]


def parse_rows(rows, hrow, cols):
    ni = cols.get("name")
    ti = cols.get("text")
    if ni is None or ti is None:
        raise hk.UserError("表头里要有「栏目」和「内容」两列（写成 项目/说明、板块/文字 也认）")
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        name = row[ni] if ni < len(row) else None
        text = row[ti] if ti < len(row) else None
        name = "" if name is None else str(name).strip()
        text = "" if text is None else str(text).strip()
        if not name and not text:
            continue
        out.append({"row": i + 1, "name": name, "canon": resolve(name), "text": text})
    return out


# ---------- 检查 ----------

def numbers_without_unit(text):
    bad = []
    for m in NUM_RE.finditer(text):
        a, b = m.start(), m.end()
        if a > 0 and text[a - 1] in "-./:：~～":
            continue
        if b < len(text) and text[b] in "-./:：~～":
            continue
        rest = text[b:b + 6].lstrip()
        if any(rest.startswith(u) for u in UNITS_SORTED):
            continue
        bad.append(m.group(1))
    return bad


def exaggerations(text):
    low = str(text or "").lower()
    hit = []
    for w in EXAG_WORDS:
        if w == "最":
            n = low.count("最")
            if n:
                hit.append("最")
            continue
        if w.lower() in low:
            hit.append(w)
    return hit


def check_contact(text):
    out = []
    t = str(text or "").strip()
    if not t:
        return out
    low = t.lower()
    mobs = MOBILE_RE.findall(t)
    lands = LAND_RE.findall(t)
    mails = [m for m in EMAIL_RE.findall(t)
             if not any(x in m.lower() for x in ("example", "test", "xxx"))]
    doms = [d for d in DOMAIN_RE.findall(t)
            if not any(x in d.lower() for x in ("example", "test", "xxx"))]
    if not (mobs or lands or mails or doms):
        out.append({"lv": "✘", "what": "联系方式缺失：没认出可用的电话、邮箱或网址",
                    "fix": "补一个 11 位手机号或座机号、带 @ 的企业邮箱，或者写公司网址"})
    ph = [w for w in PLACEHOLDERS if w in low]
    if ph:
        out.append({"lv": "⚠", "what": "联系方式里还有占位内容：" + "、".join(ph),
                    "fix": "占位符是草稿，发给客户前换成真实号码和邮箱"})
    if "@" not in t and re.search(r"邮箱|邮件|mail", low) and re.search(r"\.[a-z]{2,}", low):
        out.append({"lv": "⚠", "what": "邮箱少了 @：看起来写成了别的符号",
                    "fix": "邮箱写成 name@company.com 这种格式"})
    for run in re.findall(r"(?<!\d)(\d{7,12})(?!\d)", t):
        if MOBILE_RE.fullmatch(run) or LAND_RE.fullmatch(run):
            continue
        out.append({"lv": "⚠", "what": f"电话 {run} 位数不对（{len(run)} 位）",
                    "fix": "手机写 11 位；座机写区号+号码，比如 0571-88889999"})
    return out


def analyze(parsed, col_max=COL_MAX, total_max=TOTAL_MAX):
    secs = {k: {"name": k, "raw": [], "content": "", "count": 0, "rows": []} for k in CANON}
    problems, unknown, blank_name = [], [], []
    for p in parsed:
        if not p["name"]:
            if p["text"]:
                blank_name.append(p)
            continue
        if p["canon"] is None:
            unknown.append(p)
            continue
        s = secs[p["canon"]]
        s["raw"].append(p["text"])
        s["rows"].append(p["row"])
    for k, s in secs.items():
        s["content"] = "；".join(t for t in s["raw"] if t)
        s["count"] = count_chars(s["content"])

    total = sum(s["count"] for s in secs.values())

    for p in unknown:
        problems.append({"lv": "⚠", "where": f"第 {p['row']} 行", "row": p["row"],
                         "what": f"栏目「{p['name']}」不认识，不会被放进一页纸",
                         "fix": "改成九栏里的一个：公司、产品、客户、痛点、方案、优势、数据、案例、联系"})
    for p in blank_name:
        problems.append({"lv": "⚠", "where": f"第 {p['row']} 行", "row": p["row"],
                         "what": "这一行没写栏目，内容认不出该放哪",
                         "fix": "补上栏目名，或者删掉这一行"})

    for k in CANON:
        s = secs[k]
        if len(s["rows"]) > 1:
            problems.append({"lv": "✘", "where": f"栏目「{k}」", "row": s["rows"][0],
                             "what": f"栏目重复：出现 {len(s['rows'])} 次"
                                     f"（第 {'、'.join(str(r) for r in s['rows'])} 行），已按「；」合并",
                             "fix": "同一栏只留一行，把内容合到一行里"})
        if k in REQUIRED:
            if not s["rows"]:
                problems.append({"lv": "✘", "where": f"栏目「{k}」", "row": None,
                                 "what": f"必填栏目缺失：「{k}」没有这一行",
                                 "fix": "补一行，栏目写 " + k + "，内容写清楚"})
            elif not s["content"]:
                problems.append({"lv": "✘", "where": f"栏目「{k}」", "row": s["rows"][0],
                                 "what": f"必填栏目「{k}」内容空着",
                                 "fix": "把内容补上；确实没有就写「暂无」，别留空"})
        elif not s["content"]:
            problems.append({"lv": "·", "where": f"栏目「{k}」", "row": s["rows"][0] if s["rows"] else None,
                             "what": f"栏目「{k}」空着，一页纸上不出现这块",
                             "fix": "有就补一句；没有不影响生成"})

        if s["count"] > col_max:
            problems.append({"lv": "⚠", "where": f"栏目「{k}」", "row": s["rows"][0] if s["rows"] else None,
                             "what": f"字数超限：「{k}」{s['count']} 字，超过每栏 {col_max} 字上限",
                             "fix": f"删到 {col_max} 字以内，留最关键的；细节放方案文档里"})

    if total > total_max:
        problems.append({"lv": "⚠", "where": "汇总", "row": None,
                         "what": f"总字数超限：九栏合计 {total} 字，超过一页 {total_max} 字上限",
                         "fix": f"先删 {total - total_max} 字左右；一页纸越短越好，一般控制在 800 字以内"})

    bad_nums = numbers_without_unit(secs["数据"]["content"])
    if bad_nums:
        uniq = list(dict.fromkeys(bad_nums))
        problems.append({"lv": "⚠", "where": "栏目「数据」",
                         "row": secs["数据"]["rows"][0] if secs["数据"]["rows"] else None,
                         "what": "数据无单位：" + "、".join(uniq) + " 后面没跟 %、万、元、人、家、倍 这类单位",
                         "fix": "每个数字都带上单位，比如「复购率提升 25%」「服务门店 3000 家」"})

    for k in CANON:
        ex = exaggerations(secs[k]["content"])
        if ex:
            problems.append({"lv": "⚠", "where": f"栏目「{k}」",
                             "row": secs[k]["rows"][0] if secs[k]["rows"] else None,
                             "what": "夸大词：" + "、".join(dict.fromkeys(ex)) +
                                     "（广告法禁用绝对化用语）",
                             "fix": "换成可核对的数字或具体事实，比如「同规模客户上线平均 3 周」"})

    for c in check_contact(secs["联系"]["content"]):
        c["where"] = "栏目「联系」"
        c["row"] = secs["联系"]["rows"][0] if secs["联系"]["rows"] else None
        problems.append(c)

    order = [p for p in problems if p["lv"] == "✘"] + \
            [p for p in problems if p["lv"] == "⚠"] + \
            [p for p in problems if p["lv"] == "·"]
    return {"secs": secs, "problems": order, "total": total,
            "col_max": col_max, "total_max": total_max, "unknown": unknown}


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


def build_summary(res):
    secs = res["secs"]
    print("一、要素与字数")
    rows = []
    for k in CANON:
        s = secs[k]
        if not s["rows"]:
            st = "缺" if k in REQUIRED else "空"
        elif not s["content"]:
            st = "空"
        elif s["count"] > res["col_max"]:
            st = "超限"
        else:
            st = "✔"
        rows.append([LABEL[k], "必填" if k in REQUIRED else "选填", s["count"],
                     res["col_max"], st])
    print_table(["栏目", "必填", "字数", "上限", "状态"], rows)
    print(f"\n合计 {res['total']} 字，一页上限 {res['total_max']} 字，"
          f"余量 {res['total_max'] - res['total']} 字")

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n二、核对：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"][:10]:
        where = p["where"]
        print(f"  {p['lv']} {where}　{p['what']}")
        print(f"      → {p['fix']}")
    if len(res["problems"]) > 10:
        print(f"  （还有 {len(res['problems']) - 10} 条，见「核对表.xlsx」的「问题清单」）")
    if not res["problems"]:
        print("  没发现问题，可以直接发。")


# ---------- 生成 HTML ----------

CSS = """
@page { size: A4 portrait; margin: 9mm 10mm; }
* { box-sizing: border-box; }
html, body { margin: 0; padding: 0; }
body {
  font-family: -apple-system, "PingFang SC", "Hiragino Sans GB", "Microsoft YaHei",
               "Segoe UI", sans-serif;
  color: #1f2937; background: #e9edf2; line-height: 1.55;
  -webkit-print-color-adjust: exact; print-color-adjust: exact;
}
.page { width: 210mm; min-height: 297mm; margin: 0 auto; background: #fff;
        padding: 9mm 10mm; box-shadow: 0 2px 14px rgba(15, 23, 42, .12); }
.hero { background: #123a5e; color: #fff; border-radius: 6pt; padding: 7mm 8mm 6mm;
        position: relative; overflow: hidden; }
.hero::after { content: ""; position: absolute; right: -18mm; top: -18mm; width: 52mm;
        height: 52mm; border-radius: 50%; background: rgba(255, 255, 255, .07); }
.co { font-size: 1.55em; font-weight: 700; letter-spacing: .5px; margin: 0 0 2mm; }
.pd { font-size: 1.02em; color: #d7e6f5; margin: 0 0 3mm; }
.who { font-size: .82em; color: #b9d2e8; }
.who b { color: #fff; font-weight: 600; }
.grid { display: grid; grid-template-columns: 1fr 1fr; gap: 4mm; margin-top: 4mm; }
.sec { border: .6pt solid #d5dde6; border-left: 3pt solid #2f6f9f; border-radius: 4pt;
       padding: 3mm 3.5mm; background: #fbfcfe; page-break-inside: avoid; }
.sec h3 { margin: 0 0 1.6mm; font-size: .88em; color: #123a5e; letter-spacing: 1px; }
.sec p { margin: 0; font-size: .9em; color: #334155; }
.sec.data { border-left-color: #c2761a; background: #fffaf2; }
.sec.data h3 { color: #a2600f; }
.sec.case { border-left-color: #2f7a52; background: #f6fbf8; }
.sec.case h3 { color: #276648; }
.wide { grid-column: 1 / -1; }
.contact { margin-top: 4mm; border-top: 1.2pt solid #123a5e; padding-top: 2.5mm;
           font-size: .84em; color: #1f2937; display: flex; gap: 6mm; flex-wrap: wrap; }
.contact b { color: #123a5e; }
.foot { margin-top: 2mm; font-size: .68em; color: #94a3b8; }
@media print {
  body { background: #fff; }
  .page { width: auto; min-height: 0; margin: 0; padding: 0; box-shadow: none; }
}
"""


def esc(s):
    return html.escape(str(s or ""), quote=True)


def html_doc(res, meta):
    secs = res["secs"]
    total = res["total"]
    if total <= 300:
        scale = "1.00"
    elif total <= 500:
        scale = "0.94"
    elif total <= 650:
        scale = "0.88"
    elif total <= 800:
        scale = "0.82"
    else:
        scale = "0.76"

    co = secs["公司"]["content"] or "公司名称"
    pd = secs["产品"]["content"]
    who = secs["客户"]["content"]

    blocks = []
    for k in ("痛点", "方案", "优势", "数据"):
        c = secs[k]["content"]
        if not c:
            continue
        cls = "sec data" if k == "数据" else "sec"
        blocks.append(f'<div class="{cls}"><h3>{esc(LABEL[k])}</h3>'
                      f'<p>{esc(c).replace(chr(10), "<br>")}</p></div>')
    case = secs["案例"]["content"]
    if case:
        blocks.append(f'<div class="sec case wide"><h3>{esc(LABEL["案例"])}</h3>'
                      f'<p>{esc(case).replace(chr(10), "<br>")}</p></div>')

    contact = secs["联系"]["content"]
    contact_html = ""
    if contact:
        contact_html = (f'<div class="contact"><span><b>联系</b>　'
                        f'{esc(contact).replace(chr(10), "　")}</span></div>')

    who_html = f'<div class="who">服务客户　<b>{esc(who)}</b></div>' if who else ""

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{esc(co)} · 一页纸</title>
<style>{CSS}
.page {{ font-size: calc(9.6pt * {scale}); }}
</style>
</head>
<body>
<div class="page">
  <div class="hero">
    <div class="co">{esc(co)}</div>
    <div class="pd">{esc(pd)}</div>
    {who_html}
  </div>
  <div class="grid">
    {chr(10).join(blocks)}
  </div>
  {contact_html}
  <div class="foot">一页纸 · 打印用 A4，页边距 9mm；内容以表为准。</div>
</div>
</body>
</html>
"""


def md_doc(res, meta):
    secs = res["secs"]
    co = secs["公司"]["content"] or "公司名称"
    out = [f"# {co}", ""]
    if secs["产品"]["content"]:
        out += [f"> {secs['产品']['content']}", ""]
    if secs["客户"]["content"]:
        out += [f"**服务客户：** {secs['客户']['content']}", ""]
    for k in BODY:
        c = secs[k]["content"]
        if not c:
            continue
        out += [f"## {LABEL[k]}", "", c, ""]
    return "\n".join(out).rstrip() + "\n"


# ---------- 生成 Excel ----------

def _head(ws, row, head, fill, border, center):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = center
        c.border = border


def build_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    top = Alignment(vertical="top", wrap_text=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "要素核对"
    head = ["序号", "栏目", "必填", "字数", "上限", "状态", "内容"]
    ws.append(head)
    _head(ws, 1, head, head_fill, box, center)
    for i, k in enumerate(CANON, 2):
        s = res["secs"][k]
        if not s["rows"]:
            st = "✘ 缺这一行"
        elif not s["content"]:
            st = "✘ 内容空着" if k in REQUIRED else "· 空着"
        elif s["count"] > res["col_max"]:
            st = f"⚠ 超 {s['count'] - res['col_max']} 字"
        else:
            st = "✔"
        ws.append([i - 1, LABEL[k], "必填" if k in REQUIRED else "选填", s["count"],
                   res["col_max"], st, s["content"]])
        r = i
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
            ws.cell(r, j).alignment = top if j == 7 else center
        if st.startswith("✘"):
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = red
        elif st.startswith("⚠"):
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = yellow
        elif st.startswith("✔"):
            ws.cell(r, 6).fill = green
    for j, w in enumerate([6, 14, 7, 7, 7, 12, 78], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    ws2 = wb.create_sheet("问题清单")
    head = ["级别", "位置", "问题", "怎么改"]
    ws2.append(head)
    _head(ws2, 1, head, head_fill, box, center)
    for i, p in enumerate(res["problems"], 2):
        ws2.append([p["lv"], p["where"], p["what"], p["fix"]])
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        for j in range(1, 5):
            ws2.cell(i, j).border = box
            ws2.cell(i, j).alignment = top
            if fill:
                ws2.cell(i, j).fill = fill
    if not res["problems"]:
        ws2.cell(2, 1, "✔")
        ws2.cell(2, 2, "全部")
        ws2.cell(2, 3, "没发现问题")
        ws2.cell(2, 4, "可以直接发")
    for j, w in enumerate([6, 18, 52, 56], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("字数统计")
    ws3.append(["项目", "数值", "说明"])
    _head(ws3, 1, ["项目", "数值", "说明"], head_fill, box, center)
    rows = [
        ["九栏合计", res["total"], "重复栏目按「；」合并后计字数，空格不计"],
        ["一页上限", res["total_max"], "--total-max 可改，默认 800 字"],
        ["余量", res["total_max"] - res["total"],
         "负数说明要删字；删到 800 字以内最稳" if res["total"] <= res["total_max"] else
         f"要再删 {-res['total_max'] + res['total']} 字"],
        ["每栏上限", res["col_max"], "--col-max 可改，默认 60 字"],
        ["必备栏目", "、".join(REQUIRED), "缺一个就报 ✘"],
        ["模板顺序", " → ".join(BODY), "网页和 Markdown 都按这个顺序排"],
    ]
    for i, r in enumerate(rows, 2):
        for j, v in enumerate(r, 1):
            c = ws3.cell(i, j, v)
            c.border = box
            c.alignment = top if j == 3 else center
    ws3.cell(len(rows) + 2, 1, "数据来源：" + meta["note"]).font = Font(italic=True)
    for j, w in enumerate([16, 26, 62], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    ws3.cell(len(rows) + 3, 1, "生成日期：" + meta["date"])
    wb.save(str(out))


# ---------- 命令 ----------

def parse_limits(a):
    try:
        col_max = int(a.col_max)
        total_max = int(a.total_max)
    except (TypeError, ValueError):
        raise hk.UserError("--col-max、--total-max 要写整数，比如 60 和 800")
    if col_max <= 0 or total_max <= 0:
        raise hk.UserError("--col-max、--total-max 要大于 0")
    return col_max, total_max


def load_sheet(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, a.sheet)
    if a.sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rs in sheets:
            h, _ = find_header(rs)
            if h is not None:
                sc = 100
            else:
                sc = -1
            if sc > best[0]:
                best = (sc, (nm, rs))
        if best[0] < 0:
            raise hk.UserError("没找到要素表：表头里要有「栏目」「内容」两列")
        name, rows = best[1]
    hrow, cols = find_header(rows)
    if hrow is None or cols.get("name") is None or cols.get("text") is None:
        raise hk.UserError(f"「{name}」里没找到表头：要有「栏目」和「内容」两列，"
                           "表头放在前几行，别合并单元格")
    parsed = parse_rows(rows, hrow, cols)
    if not parsed:
        raise hk.UserError(f"「{name}」里只有表头，没有内容；先跑 sample 看看表该怎么填")
    return f, name, parsed


def cmd_build(a):
    if not getattr(a, "file", None):
        raise hk.UserError("build 要指定要素表：build 一页纸要素.xlsx")
    col_max, total_max = parse_limits(a)
    f, sheet, parsed = load_sheet(a)
    res = analyze(parsed, col_max, total_max)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    html_p = hk.new_path(out_dir / "网页.html")
    md_p = hk.new_path(out_dir / "一页纸.md")
    xls_p = hk.new_path(out_dir / "核对表.xlsx")
    from datetime import date
    meta = {"note": f"{f.name}（工作表「{sheet}」）", "date": date.today().isoformat()}
    html_p.write_text(html_doc(res, meta), encoding="utf-8")
    md_p.write_text(md_doc(res, meta), encoding="utf-8")
    build_xlsx(xls_p, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）{len(parsed)} 行")
    print("认出栏目：" + "、".join(k for k in CANON if res["secs"][k]["rows"]))
    if res["unknown"]:
        print("不认识：" + "、".join(p["name"] for p in res["unknown"]))
    print()
    build_summary(res)
    print("\n已生成：")
    print(f"  {html_p}\n    单文件网页，浏览器打开、Ctrl+P 按 A4 打印就是一页")
    print(f"  {md_p}\n    Markdown 版，贴到文档或邮件里")
    print(f"  {xls_p}\n    要素核对 + 问题清单 + 字数统计")
    print("\n改过要素表之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def check_file(a):
    col_max, total_max = parse_limits(a)
    f, sheet, parsed = load_sheet(a)
    res = analyze(parsed, col_max, total_max)
    p = res["problems"]
    bad = [x for x in p if x["lv"] == "✘"]
    warn = [x for x in p if x["lv"] == "⚠"]
    info = [x for x in p if x["lv"] == "·"]
    print(f"体检：{f.name}（工作表「{sheet}」）{len(parsed)} 行，合计 {res['total']} 字")
    print(f"✘ {len(bad)} 条　⚠ {len(warn)} 条　· {len(info)} 条，共 {len(p)} 条\n")
    for x in p:
        print(f"  {x['lv']} {x['where']}　{x['what']}")
        print(f"      → {x['fix']}")
    if not p:
        print("  没发现问题。")
    print(f"\n汇总：合计 {res['total']} 字（上限 {total_max}），"
          f"必填 {sum(1 for k in REQUIRED if res['secs'][k]['content'])}/{len(REQUIRED)} 栏有内容")
    return 0


def cmd_check(a):
    if getattr(a, "file", None):
        return check_file(a)
    col_max, total_max = parse_limits(a)

    print("内置例子自检（一页纸说明）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def S(row, name, text):
        return {"row": row, "name": name, "canon": resolve(name), "text": text}

    base = [
        S(2, "公司", "启明科技"),
        S(3, "产品", "温控小管家"),
        S(4, "客户", "食品加工厂"),
        S(5, "痛点", "温度超标几小时才发现"),
        S(6, "方案", "加装传感器自动报警"),
        S(7, "优势", "两小时装完"),
        S(8, "数据", "已装机 1200 台"),
        S(9, "案例", "某厂一年少报废 18 万元"),
        S(10, "联系", "电话 13912345678"),
    ]
    r = analyze(base, 60, 800)

    print("\n例子 1：九栏齐全，字数正好")
    ok(r["total"] == 70, f"字数 4+5+5+10+9+5+8+11+13 = {r['total']}（应 70）")
    ok(r["secs"]["痛点"]["count"] == 10, f"「痛点」{r['secs']['痛点']['count']} 字（应 10）")
    ok(not r["problems"], "九栏齐全、有单位、有电话 → 没有 ✘ 和 ⚠")
    ok(resolve("公司名称") == "公司" and resolve("联系方式") == "联系",
       "别名「公司名称」「联系方式」都认")

    print("\n例子 2：必填栏目缺失")
    miss = [x for x in base if x["canon"] != "客户"]
    r2 = analyze(miss, 60, 800)
    ok(any(p["lv"] == "✘" and "必填栏目缺失" in p["what"] and "客户" in p["what"]
           for p in r2["problems"]), "去掉「客户」→ ✘ 必填栏目缺失")

    print("\n例子 3：每栏字数超限（--col-max 9）")
    r3 = analyze(base, 9, 800)
    ok(any(p["lv"] == "⚠" and "字数超限" in p["what"] and "痛点" in p["what"]
           for p in r3["problems"]), "「痛点」10 字超 9 字上限 → ⚠")
    ok(not any(p["lv"] == "⚠" and "字数超限" in p["what"] and "产品" in p["what"]
               for p in r3["problems"]), "「产品」5 字没超 → 不报")

    print("\n例子 4：总字数超限（--total-max 60）")
    r4 = analyze(base, 60, 60)
    ok(any(p["lv"] == "⚠" and "总字数超限" in p["what"] for p in r4["problems"]),
       "合计 70 字超 60 → ⚠ 总字数超限")
    ok(not any("总字数超限" in p["what"] for p in r["problems"]),
       "上限 800 时不报")

    print("\n例子 5：数据无单位")
    bad = [x for x in base if x["canon"] != "数据"] + [S(8, "数据", "复购率提升 25，客单价提升 4.2")]
    r5 = analyze(bad, 60, 800)
    ok(any(p["lv"] == "⚠" and "数据无单位" in p["what"] and "25" in p["what"] and "4.2" in p["what"]
           for p in r5["problems"]), "25、4.2 没单位 → ⚠，两个都点名")
    ok(numbers_without_unit("已装机 1200 台") == [], "「1200 台」有单位 → 不报")
    ok(numbers_without_unit("效率提升 30%") == [], "「30%」有单位 → 不报")
    ok(numbers_without_unit("服务 3000 万用户") == [], "「3000 万」有单位 → 不报")
    ok(numbers_without_unit("2024-2026 年") == [], "年份区间不算没单位")

    print("\n例子 6：联系方式缺失与格式")
    no_c = [x for x in base if x["canon"] != "联系"] + [S(10, "联系", "联系人 王经理")]
    r6 = analyze(no_c, 60, 800)
    ok(any(p["lv"] == "✘" and "联系方式缺失" in p["what"] for p in r6["problems"]),
       "只写联系人、没有电话邮箱 → ✘ 联系方式缺失")
    bad_c = [x for x in base if x["canon"] != "联系"] + [S(10, "联系", "电话 1380000　邮箱 a#b.com")]
    r6b = analyze(bad_c, 60, 800)
    ok(any(p["lv"] == "⚠" and "位数不对" in p["what"] for p in r6b["problems"]),
       "电话 7 位 → ⚠ 位数不对")
    ok(any(p["lv"] == "⚠" and "少了 @" in p["what"] for p in r6b["problems"]),
       "邮箱写成 a#b.com → ⚠ 少了 @")
    r6c = analyze([x for x in base if x["canon"] != "联系"] + [S(10, "联系", "电话 13800000000")],
                  60, 800)
    ok(not any(p["lv"] == "✘" for p in r6c["problems"]), "11 位手机号 → 不报 ✘")

    print("\n例子 7：夸大词")
    ex = [x for x in base if x["canon"] != "优势"] + [S(7, "优势", "行业唯一，效果第一，顶级团队")]
    r7 = analyze(ex, 60, 800)
    got = next((p["what"] for p in r7["problems"] if "夸大词" in p["what"]), "")
    ok("唯一" in got and "第一" in got and "顶级" in got, f"唯一、第一、顶级都点名：{got}")
    ok(exaggerations("最近上线 3 周") == ["最"],
       "「最」字按规则一律标出，人工再判断是不是「最近」这种中性词")

    print("\n例子 8：栏目重复与不认识的栏目")
    dup = base + [S(11, "痛点", "补货靠经验")]
    r8 = analyze(dup, 60, 800)
    ok(any(p["lv"] == "✘" and "栏目重复" in p["what"] for p in r8["problems"]),
       "「痛点」写两行 → ✘ 栏目重复")
    ok("补货靠经验" in r8["secs"]["痛点"]["content"], "重复栏目按「；」合并，内容不丢")
    r8b = analyze(base + [S(11, "融资情况", "2025 年完成 A 轮")], 60, 800)
    ok(any(p["lv"] == "⚠" and "不认识" in p["what"] for p in r8b["problems"]),
       "「融资情况」→ ⚠ 栏目不认识")

    print("\n例子 9：HTML 和 Markdown 的顺序")
    order = [r["secs"][k]["name"] for k in BODY]
    ok(order == ["痛点", "方案", "优势", "数据", "案例", "联系"],
       "正文顺序：痛点 → 方案 → 优势 → 数据 → 案例 → 联系")
    h = html_doc(r, {"note": "例子", "date": "2026-12-07"})
    pos = [h.find(LABEL[k]) for k in ("痛点", "方案", "优势", "数据", "案例")]
    ok(all(a < b for a, b in zip(pos, pos[1:])) and all(x > 0 for x in pos),
       "HTML 里五块按模板顺序出现")
    ok("@page" in h and "A4" in h, "HTML 带 A4 打印样式")
    ok("13912345678" in h and "启明科技" in h, "HTML 里带上电话和公司名")
    m = md_doc(r, {"note": "例子", "date": "2026-12-07"})
    ok(m.startswith("# 启明科技") and "## 客户痛点" in m and "## 联系我们" in m,
       "Markdown 有标题、痛点、联系三块")
    ok("<script" not in h.lower(), "HTML 里没有脚本")
    ok(esc("<b>x</b>") == "&lt;b&gt;x&lt;/b&gt;", "内容里的尖括号会转义，不会破坏网页")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：字数、必填缺失、每栏超限、总字数、数据单位、联系方式、夸大词、"
          "栏目重复、模板顺序、HTML/Markdown 都对。")
    return 0


SAMPLE_ROWS = [
    ("公司", "杭州云澈智能科技有限公司"),
    ("产品", "云澈门店经营助手：门店补货、滞销预警、会员复购，一套系统管到底"),
    ("客户", "连锁便利店、社区超市、区域连锁药房"),
    ("痛点", "门店靠店长经验订货，畅销品经常断货、滞销品占着货架和现金；总部看不到各店真实库存，"
             "补货靠电话和表格，一周才核对一次，错过旺季才发现问题。"),
    ("方案", "接入收银和进销存数据，按每家门店的历史销量算安全库存，每天早上生成补货建议；"
             "总部一屏看全部门店的库存、滞销和缺货，缺货预警直接推到店长手机。"),
    ("优势", "业内唯一能做到当天开通；算法效果第一；顶级实施团队；价格最低。"),
    ("数据", "已服务门店 3000 家；缺货率下降 18%；复购率提升 25；客单价提升 4.2；"
             "上线周期 3 周；满意度 96 分。"),
    ("案例", "杭州某 12 家门店的社区连锁，上线 3 个月缺货率从 9% 降到 4%，"
             "店长每天订货时间从 40 分钟降到 10 分钟。"),
    ("联系", "联系人 王经理　电话 1380000　邮箱 yunche#example.com　微信 yunche01"),
    ("痛点", "补货全靠经验，断货和滞销同时存在。"),
    ("融资情况", "2025 年完成 A 轮，投资方为某产业基金。"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "一页纸要素.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "一页纸要素.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "一页纸要素"
    ws["A1"] = "一页纸要素（示例，公司、电话、邮箱都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["栏目", "内容"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, (name, text) in enumerate(SAMPLE_ROWS, 4):
        ws.cell(i, 1, name)
        c = ws.cell(i, 2, text)
        c.alignment = Alignment(vertical="top", wrap_text=True)
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 88

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "痛点 86 字、方案 70 字，都超过每栏 60 字上限 → ⚠ 字数超限。",
        "痛点写了两行 → ✘ 栏目重复（按「；」合并，内容不丢）。",
        "优势里有 唯一、第一、顶级、最 → ⚠ 夸大词（广告法禁用绝对化用语）。",
        "数据里「复购率提升 25」「客单价提升 4.2」没写单位 → ⚠ 数据无单位。",
        "联系方式：电话只有 7 位、邮箱写成 yunche#example.com（少了 @）→ ⚠ 联系方式格式，且认不出可用电话/邮箱 → ✘ 联系方式缺失。",
        "最后一行栏目写「融资情况」→ ⚠ 栏目不认识，不会被放进一页纸。",
        "总字数不到 800，想看总字数超限就加参数：build 一页纸要素.xlsx --total-max 300。",
        "跑 build 一页纸要素.xlsx 出网页.html、一页纸.md、核对表.xlsx。",
    ]
    for i, t in enumerate(lines, 3):
        c = ws2.cell(i, 1, t)
        c.alignment = Alignment(vertical="top", wrap_text=True)
    ws2.column_dimensions["A"].width = 100

    wb.save(str(out))
    print(f"已存：{out}（一页纸要素 11 行 + 说明）")
    print("故意留的：痛点超 60 字、痛点重复、优势夸大词、数据两个数没单位、"
          "电话 7 位、邮箱少了 @、栏目「融资情况」不认识。")
    print("\n接着跑：build 一页纸要素.xlsx　（出网页.html、一页纸.md、核对表.xlsx）")
    print("　　　　build 一页纸要素.xlsx --total-max 300　（看总字数超限）")
    print("　　　　check 一页纸要素.xlsx　（只体检，不出文件）")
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
    p = argparse.ArgumentParser(prog="yiyz.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("build", help="生成一页纸：网页.html、一页纸.md、核对表.xlsx")
    c.add_argument("file", nargs="?", help="一页纸要素表（xlsx/csv）")
    c.add_argument("--sheet", help="要素表在 Excel 的第几张表")
    c.add_argument("--col-max", default=str(COL_MAX), help="每栏字数上限，默认 60")
    c.add_argument("--total-max", default=str(TOTAL_MAX), help="一页总字数上限，默认 800")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件时自检算法；带要素表时只体检、不出文件")
    c.add_argument("file", nargs="?", help="一页纸要素表（可省）")
    c.add_argument("--sheet", help="要素表在 Excel 的第几张表")
    c.add_argument("--col-max", default=str(COL_MAX), help="每栏字数上限，默认 60")
    c.add_argument("--total-max", default=str(TOTAL_MAX), help="一页总字数上限，默认 800")

    c = s.add_parser("sample", help="造示例：一页纸要素 11 行，含超字、重复、夸大词、缺单位")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"build": cmd_build, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
