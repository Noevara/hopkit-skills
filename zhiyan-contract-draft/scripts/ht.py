"""合同起草·借条：借条、欠条、收条、借款合同、房屋租赁合同、合伙协议，按填好的信息出 Word，金额自动写大写；检查利率有没有超过上限、缺不缺要素；检查别人给的合同、借条有哪些坑。本机运行，不联网。不是律师意见。"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
from pathlib import Path

import hk_route as hk
from ht_tpl import ALIAS, B, FIELDS, INTRO, LAWS, MAKERS, TIPS, TITLE

LPR = 3.0  # 2025 年 5 月起的一年期 LPR，签约当月的以全国银行间同业拆借中心公布为准
DISCLAIM = "模板和检查只作参考，不是律师意见；金额大、情况复杂的，找律师看一遍，或打 12348 法律服务热线。"
DIG = "零壹贰叁肆伍陆柒捌玖"
UP_RE = r"[零壹贰叁肆伍陆柒捌玖拾佰仟万亿]*[壹贰叁肆伍陆柒捌玖][零壹贰叁肆伍陆柒捌玖拾佰仟万亿]*[元圆](?:[零壹贰叁肆伍陆柒捌玖][角分])*整?"


# ---------- 金额 ----------

def cn_amount(x):
    """50000.5 → 伍万元伍角；票据写法：到元的加「整」"""
    x = round(float(x) + 1e-9, 2)
    if x < 0:
        raise hk.UserError("金额不能是负数")
    n, frac = int(x), round((x - int(x)) * 100)
    jiao, fen = divmod(frac, 10)

    def group(g):
        s, z = "", False
        for pos in (3, 2, 1, 0):
            d = g // 10 ** pos % 10
            if d == 0:
                z = bool(s)
            else:
                if z:
                    s += "零"
                    z = False
                s += DIG[d] + ("", "拾", "佰", "仟")[pos]
        return s

    gs, t = [], n
    while t:
        gs.append(t % 10000)
        t //= 10000
    res, started, zero = "", False, False
    for i in range(len(gs) - 1, -1, -1):
        g = gs[i]
        if g == 0:
            zero = zero or started
            continue
        if started and (zero or g < 1000):
            res += "零"
        res += group(g) + ("", "万", "亿", "万亿")[i]
        started, zero = True, False
    out = res + "元" if n else ""
    if jiao == 0 and fen == 0:
        return (out or "零元") + "整"
    if jiao:
        out += DIG[jiao] + "角"
    elif n:
        out += "零"
    if fen:
        out += DIG[fen] + "分"
    return out


CN_VAL = {c: i for i, c in enumerate(DIG)} | {c: i for i, c in enumerate("〇一二三四五六七八九")} | {"两": 2}


def cn_to_num(s):
    total = section = num = 0
    dec = 0.0
    for ch in s:
        if ch in CN_VAL:
            num = CN_VAL[ch]
        elif ch in "拾十佰百仟千":
            u = {"拾": 10, "十": 10, "佰": 100, "百": 100, "仟": 1000, "千": 1000}[ch]
            section += (num or 1) * u
            num = 0
        elif ch == "万":
            total += (section + num) * 10000
            section = num = 0
        elif ch == "亿":
            total = (total + section + num) * 100000000
            section = num = 0
        elif ch in "元圆":
            total += section + num
            section = num = 0
        elif ch == "角":
            dec += num * 0.1
            num = 0
        elif ch == "分":
            dec += num * 0.01
            num = 0
    total += section + num
    return round(total + dec, 2)


def parse_money(s, what="金额"):
    if s is None or str(s).strip() == "":
        return None
    t = str(s).strip().replace(",", "").replace("，", "").replace("¥", "").replace("￥", "").replace("人民币", "").replace(" ", "")
    if re.search(r"[壹贰叁肆伍陆柒捌玖]", t):
        return cn_to_num(t)
    m = re.fullmatch(r"(\d+(?:\.\d+)?)(万|千|k|K|w|W)?元?", t)
    if not m:
        raise hk.UserError(f"{what}「{s}」看不懂，写数字，比如 50000 或 5万")
    v = float(m[1]) * {"万": 10000, "w": 10000, "W": 10000, "千": 1000, "k": 1000, "K": 1000}.get(m[2] or "", 1)
    return round(v, 2)


def yuan(x):
    return f"{x:,.2f}"


# ---------- 利率、日期 ----------

def parse_rate(s, what="利率"):
    """→ (年化 %, 原写法)；不计息 → (0, …)"""
    if s is None or str(s).strip() == "":
        return None
    t = str(s).strip().replace(" ", "").replace("％", "%")
    if t in ("无", "0", "0%", "不计息", "不计利息", "没有", "免息", "无息"):
        return 0.0, "不计利息"
    m = re.fullmatch(r"(年|月|日)?(?:利率|息)?(\d+(?:\.\d+)?)(%|分|厘)?", t)
    if not m or (m[3] in ("分", "厘") and m[1] != "月"):
        raise hk.UserError(f"{what}「{s}」看不懂：写成年利率 3.65% 或 月1%、日0.05%（民间说的「月息1分」写 月1%）")
    v = float(m[2])
    if m[3] == "分":
        v = v * 1.0
    elif m[3] == "厘":
        v = v * 0.1
    unit = m[1] or "年"
    ann = v * {"年": 1, "月": 12, "日": 365}[unit]
    return round(ann, 4), (unit, v)


def to_date(s, what="日期"):
    if s is None or str(s).strip() == "":
        return None
    t = str(s).strip()
    if t in ("今天", "today"):
        return dt.date.today()
    m = re.fullmatch(r"(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?", t) or re.fullmatch(r"(\d{4})(\d{2})(\d{2})", t)
    if not m:
        raise hk.UserError(f"{what}「{s}」看不懂，写成 2026-03-01 这样")
    try:
        return dt.date(int(m[1]), int(m[2]), int(m[3]))
    except ValueError:
        raise hk.UserError(f"{what}「{s}」不是有效的日子") from None


def ds(d):
    return f"{d.year} 年 {d.month} 月 {d.day} 日"


def add_months(d, n):
    y, m = divmod(d.month - 1 + n, 12)
    y, m = d.year + y, m + 1
    last = (dt.date(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1)).day
    return dt.date(y, m, min(d.day, last))


def num_fmt(v):
    return f"{v:g}"


# ---------- 填写的信息 ----------

class Ctx:
    def __init__(self, kind, data):
        self.kind, self.f = kind, data

    def has(self, k):
        return bool(str(self.f.get(k, "") or "").strip())

    def v(self, k, default=B):
        return str(self.f[k]).strip() if self.has(k) else default

    def money(self, k):
        return parse_money(self.f.get(k), k)

    def amt(self, k):
        x = self.money(k)
        return f"{cn_amount(x)}（¥{yuan(x)}）" if x is not None else f"（大写）{B}（¥{B}）"

    def date(self, k):
        return to_date(self.f.get(k), k)

    def d(self, k, today=False):
        x = self.date(k) or (dt.date.today() if today else None)
        return ds(x) if x else "　　　　年　　月　　日"

    def rate(self, k):
        return parse_rate(self.f.get(k), k)

    def rtxt(self, k):
        r = self.rate(k)
        if not r:
            return f"年利率{B}%"
        ann, (unit, v) = r
        return f"年利率 {num_fmt(ann)}%" if unit == "年" else f"{unit}利率 {num_fmt(v)}%（折合年利率 {num_fmt(round(ann, 2))}%）"

    def is_org(self, k):
        return bool(re.search(r"公司|中心|厂|店|工作室|合作社|集团|事务所|商行", self.v(k, "")))

    def months(self, a, b):
        x, y = self.date(a), self.date(b)
        if not (x and y) or y <= x:
            return None
        for n in range(1, 241):
            if add_months(x, n) - dt.timedelta(days=1) == y:
                return n
        return None

    def items(self, k):
        return [x.strip() for x in re.split(r"[、，,；;\n]", self.v(k, "")) if x.strip()]

    def partners(self):
        ids = {int(m[1]) for k in self.f if (m := re.fullmatch(r"合伙人(\d+)", k)) and self.has(k)}
        return sorted(ids | {1, 2})


def norm_kind(s):
    k = ALIAS.get(str(s).strip())
    if not k:
        raise hk.UserError(f"没有「{s}」这种模板。能写的：{'、'.join(FIELDS)}（跑 types 看说明）")
    return k


def read_data(a):
    data = {}
    if getattr(a, "data", None):
        f = hk.need_file(a.data, ".txt", ".json", ".md")
        if f.suffix.lower() == ".json":
            try:
                data.update({str(k).strip(): str(v) for k, v in json.loads(f.read_text(encoding="utf-8")).items() if v not in (None, "")})
            except json.JSONDecodeError as e:
                raise hk.UserError(f"{f.name} 不是有效的 JSON：{e}") from None
        else:
            for line in f.read_text(encoding="utf-8-sig").splitlines():
                line = line.strip()
                if not line or line.startswith("#"):
                    continue
                m = re.match(r"([^：:=]+)[：:=](.*)", line)
                if m and m[2].strip():
                    data[m[1].strip()] = m[2].strip()
    for x in getattr(a, "set", None) or []:
        m = re.match(r"([^：:=]+)[：:=](.*)", x)
        if not m:
            raise hk.UserError(f"「{x}」看不懂，写成 名称=内容，比如 出借人=张三")
        data[m[1].strip()] = m[2].strip()
    return data


def id_ok(s):
    """18 位身份证号校验位"""
    s = s.strip().upper()
    if not re.fullmatch(r"\d{17}[\dX]", s):
        return False
    w = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2]
    return "10X98765432"[sum(int(a) * b for a, b in zip(s[:17], w)) % 11] == s[17]


def cap_text(lpr, given):
    src = "你给的数" if given else "2025 年 5 月起的数，签约当月的以全国银行间同业拆借中心公布的为准，用 --lpr 改"
    return f"四倍 LPR 是 {num_fmt(round(lpr * 4, 2))}%，一年期 LPR 按 {num_fmt(lpr)}% 算：{src}"


def validate(kind, c, lpr, given):
    """→ [(级别, 话)]：✘ 要改，⚠ 留意，· 说明"""
    out = []
    cap = round(lpr * 4, 4)
    for k, v in c.f.items():
        if k.endswith("身份证") and re.fullmatch(r"[\dXx]{15,18}", v.strip()) and len(v.strip()) == 18 and not id_ok(v):
            out.append(("✘", f"{k}「{v}」最后一位校验不对，可能抄错了，对着身份证再核一遍"))
        elif k.endswith("身份证") and re.fullmatch(r"\d{6,17}", v.strip()):
            out.append(("⚠", f"{k}「{v}」不是 18 位，核对一下（公司写 18 位统一社会信用代码）"))
    if kind in ("借条", "借款合同", "欠条"):
        a, b = c.date("借款日") if kind != "欠条" else None, c.date("还款日")
        if a and b and b <= a:
            raise hk.UserError("还款日要在借款日之后")
        r = c.rate("利率") if kind != "欠条" else None
        p = c.money("金额")
        if kind != "欠条":
            if r is None:
                out.append(("·", "没填利率，按「不计利息」写。要利息就加 利率=年3.65% 这样的写法（自然人之间没写利息的，法院视为没有利息）"))
            elif r[0] > cap:
                out.append(("✘", f"利率折合年 {num_fmt(round(r[0], 2))}%，超过上限，超出的部分法院不支持，改到 {num_fmt(cap)}% 以内。{cap_text(lpr, given)}"))
            elif r[0] > 0:
                out.append(("·", f"利率折合年 {num_fmt(round(r[0], 2))}%，没超上限。{cap_text(lpr, given)}"))
            if r and r[0] > 0 and p and a and b:
                days = (b - a).days
                out.append(("·", f"按 {days} 天算，到期利息约 {yuan(round(p * r[0] / 100 * days / 365, 2))} 元，本息合计约 {yuan(round(p * (1 + r[0] / 100 * days / 365), 2))} 元"))
        o = c.rate("逾期利率")
        if o and o[0] > cap:
            out.append(("✘", f"逾期利率折合年 {num_fmt(round(o[0], 2))}%，超过四倍 LPR（{num_fmt(cap)}%）；逾期利息、违约金、其他费用加起来也不能超过这个数"))
        if kind != "欠条" and p and p >= 50000 and "现金" in c.v("交付方式", ""):
            out.append(("⚠", "大额借款用现金交付，打官司时要证明钱真的给了（取款记录、证人），最好改成银行转账、备注「借款」"))
        if kind == "欠条" and not c.has("还款日"):
            out.append(("⚠", "没写还款日：可以随时要求还，但要给对方合理期限；三年诉讼时效从宽限期届满起算，最好写明日期"))
        if kind == "借款合同" and c.has("保证人") and not c.has("保证人身份证"):
            out.append(("⚠", "有保证人但没写保证人身份证号"))
    if kind == "租房":
        a, b = c.date("起租日"), c.date("到期日")
        if a and b:
            if b <= a:
                raise hk.UserError("到期日要在起租日之后")
            if (b - a).days > 365 * 20 + 5:
                out.append(("✘", "租期超过二十年，超过部分无效（民法典第七百零五条），改到二十年以内"))
        rent, dep = c.money("月租金"), c.money("押金")
        if rent and dep and dep > rent * 3:
            out.append(("⚠", f"押金 {yuan(dep)} 元超过三个月租金，偏高；押金一般是一到两个月租金，部分城市对押金另有规定，查当地住房租赁的规定"))
        if rent and a and b:
            n = c.months("起租日", "到期日")
            if n:
                out.append(("·", f"租期 {n} 个月，租金合计 {yuan(rent * n)} 元"))
        if not c.has("产权证号"):
            out.append(("⚠", "没写产权证号：签约前看房东的不动产权证和身份证原件，名字要对得上；二房东要看原房东同意转租的书面文件"))
    if kind == "合伙":
        tot, bad = 0.0, []
        for i in c.partners():
            k = f"合伙人{i}比例"
            if c.has(k):
                m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*%?", c.v(k))
                if not m:
                    raise hk.UserError(f"{k}「{c.v(k)}」写数字，比如 60")
                tot += float(m[1])
            else:
                bad.append(k)
        if not bad and abs(tot - 100) > 0.01:
            out.append(("✘", f"利润分配比例加起来是 {num_fmt(tot)}%，不是 100%"))
        if not c.has("亏损分担"):
            out.append(("·", "没写亏损怎么分担，按利润分配比例写；有人只出技术不想担亏损的，要单独写清楚"))
        if not c.has("执行人"):
            out.append(("⚠", "没写谁负责日常经营：管事的人、拿不拿工资不说清楚，最容易吵架"))
        if any(re.search(r"保底|固定回报|固定收益|只分红不担|不承担亏损", c.v(k, "")) for k in c.f):
            out.append(("⚠", "有「保底 / 固定回报 / 不担亏损」的约定：只拿固定收益、不担风险的，法院可能认定是借款而不是合伙"))
    return out


def missing(kind, c):
    keys = [k for k, need, _, _ in FIELDS[kind] if need]
    if kind == "合伙":
        keys = [k for k in keys if not re.match(r"合伙人\d", k)]
        for i in c.partners():
            keys += [f"合伙人{i}", f"合伙人{i}身份证", f"合伙人{i}出资", f"合伙人{i}比例"]
    return [k for k in keys if not c.has(k)]


# ---------- Word ----------

def _run(p, text, size=12, font="宋体", bold=False):
    from docx.oxml.ns import qn
    from docx.shared import Pt
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
    r.font.size = Pt(size)
    r.bold = bold
    return r


def render(blocks, out, note_title, notes, size=12):
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.top_margin = s.bottom_margin = Cm(2.54)
    s.left_margin = s.right_margin = Cm(2.8)

    def para(text="", align=None, indent=True, sz=size, font="宋体", bold=False, before=0, after=0, left=None):
        q = doc.add_paragraph()
        pf = q.paragraph_format
        pf.line_spacing = 1.5
        pf.space_before, pf.space_after = Pt(before), Pt(after)
        if indent:
            pf.first_line_indent = Pt(sz * 2)
        if left is not None:
            pf.left_indent = left
        if align is not None:
            pf.alignment = align
        if text:
            _run(q, text, sz, font, bold)
        return q

    def noborder(t):
        bd = OxmlElement("w:tblBorders")
        for e in ("top", "left", "bottom", "right", "insideH", "insideV"):
            x = OxmlElement(f"w:{e}")
            x.set(qn("w:val"), "nil")
            bd.append(x)
        t._tbl.tblPr.append(bd)

    for b in blocks:
        k = b[0]
        if k == "title":
            para(b[1], WD_ALIGN_PARAGRAPH.CENTER, False, 22 if size >= 14 else 18, "黑体", True, after=12)
        elif k == "title2":
            para(b[1], WD_ALIGN_PARAGRAPH.CENTER, False, 15, "黑体", True, after=6)
        elif k == "p":
            para(b[1])
        elif k == "p0":
            para(b[1], indent=False)
        elif k == "c":
            para(b[1], indent=False, font="黑体", bold=True, before=4)
            for t in b[2]:
                para(t)
        elif k == "sign":
            for i, t in enumerate(b[1]):
                para(t, indent=False, left=Cm(6.5), before=24 if i == 0 else 0, after=12 if i == 0 else 0)
        elif k == "sign2":
            groups = b[1]
            per = 2
            para(before=6)
            for st in range(0, len(groups), per):
                g = groups[st:st + per]
                t = doc.add_table(rows=1, cols=per)
                noborder(t)
                for j, lines in enumerate(g):
                    cell = t.cell(0, j)
                    cell.paragraphs[0].text = ""
                    for li, line in enumerate(lines):
                        q = cell.paragraphs[0] if li == 0 else cell.add_paragraph()
                        q.paragraph_format.line_spacing = 2.0
                        _run(q, line, size)
                para()
        elif k == "table":
            head, rows = b[1], b[2]
            t = doc.add_table(rows=len(rows) + 1, cols=len(head))
            t.style = "Table Grid"
            t.alignment = WD_TABLE_ALIGNMENT.CENTER
            for i, r in enumerate([head] + rows):
                for j, v in enumerate(r):
                    cell = t.cell(i, j)
                    cell.paragraphs[0].text = ""
                    _run(cell.paragraphs[0], str(v), 11, "黑体" if i == 0 else "宋体", i == 0)
                    cell.paragraphs[0].paragraph_format.line_spacing = 1.4
        elif k == "break":
            doc.add_page_break()
    doc.add_page_break()
    para(note_title, WD_ALIGN_PARAGRAPH.CENTER, False, 15, "黑体", True, after=6)
    for t in notes:
        para(t, indent=False, sz=11)
    doc.save(str(out))
    return out


# ---------- 命令 ----------

def cmd_types(a):
    print("能写的模板：")
    for k in FIELDS:
        print(f"  {k}：{INTRO[k]}")
    print("\n先跑 fields 看要填什么，或者 fields 类型 --out 信息.txt 出一份填写单。")
    return 0


def cmd_fields(a):
    kind = norm_kind(a.kind)
    rows = FIELDS[kind]
    if a.out:
        out = hk.new_path(Path(a.out).expanduser().with_suffix(".txt"))
        lines = [f"# {TITLE[kind].replace('　', '')}填写单：冒号后面填内容，不知道的空着（Word 里会留空）。带 * 的必填。", ""]
        for k, need, hint, default in rows:
            if hint or default:
                lines.append(f"# {'* ' if need else ''}{hint}{'（不填就写：' + default + '）' if default else ''}")
            elif need:
                lines.append("# * 必填")
            lines.append(f"{k}：")
        out.write_text("\n".join(lines) + "\n", encoding="utf-8")
        print(f"填写单：{out}\n填好后：draft {kind} --data {out}")
        return 0
    print(f"{TITLE[kind].replace('　', '')}要填的（* 必填）：")
    for k, need, hint, default in rows:
        extra = "；".join(x for x in (hint, f"默认 {default}" if default else "") if x)
        print(f"  {'*' if need else ' '} {k}" + (f"：{extra}" if extra else ""))
    if kind == "合伙":
        print("  合伙人不止两个的，接着写 合伙人3、合伙人3身份证、合伙人3出资、合伙人3比例……；住址、电话写 合伙人1住址、合伙人1电话。")
    print(f"\n写法：draft {kind} --set 名称=内容 名称=内容 …，或者 --data 填写单.txt")
    return 0


def cmd_draft(a):
    kind = norm_kind(a.kind)
    data = read_data(a)
    known = {k for k, *_ in FIELDS[kind]}
    unknown = [k for k in data if k not in known and not (kind == "合伙" and re.fullmatch(r"合伙人\d+(身份证|出资|比例|住址|电话)?", k))
               and not re.fullmatch(r"(出借人|借款人|保证人|出租人|承租人|欠款人|债权人|收款人|付款人)(住址|电话|身份证)", k)]
    if unknown:
        raise hk.UserError(f"不认识的名称：{'、'.join(unknown)}。跑 fields {kind} 看能填哪些")
    used = []
    for k, _, _, default in FIELDS[kind]:
        if default and not str(data.get(k, "")).strip():
            data[k] = default
            used.append(f"{k}={default}")
    c = Ctx(kind, data)
    blocks = MAKERS[kind](c)
    probs = validate(kind, c, a.lpr or LPR, a.lpr is not None)
    miss = missing(kind, c)
    who = next((c.v(k) for k in ("借款人", "欠款人", "付款人", "承租人", "项目") if c.has(k)), "")
    name = TITLE[kind].replace("　", "") + (f"_{who}" if who else "")
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".docx") if a.out else Path.cwd() / f"{name}.docx")
    notes = []
    if miss:
        notes.append(f"□ 还空着：{'、'.join(miss)}。Word 里留了下划线，打印后手写也行，签字前一定填完。")
    notes += [f"{'□' if lv != '·' else '·'} {('要改：' if lv == '✘' else '留意：' if lv == '⚠' else '')}{t.replace('，用 --lpr 改', '')}" for lv, t in probs]
    notes += ["□ " + t for t in TIPS.get(kind, [])]
    notes += ["□ 金额大写、小写对一遍；日期、名字、身份证号对着证件核一遍。",
              "□ 双方当面签名" + ("、按手印" if kind in ("借条", "欠条", "借款合同", "合伙") else "") + "，每页可以骑缝签名；原件各自收好。",
              "· " + DISCLAIM]
    render(blocks, out, "签字前核对（打印前删掉这一页）", notes, 14 if kind in ("借条", "欠条", "收条") else 12)
    print(f"{TITLE[kind].replace('　', '')}：{out}")
    if used:
        print("用了默认写法：" + "，".join(used) + "（要改就 --set 名称=内容）")
    if miss:
        print(f"还空着（Word 里留了空）：{'、'.join(miss)}")
    for lv, t in probs:
        print(f"{lv} {t}")
    print("最后一页是签字前的核对清单，打印前删掉。\n" + DISCLAIM)
    return 1 if any(lv == "✘" for lv, _ in probs) and a.strict else 0


def cmd_amount(a):
    for s in a.values:
        if re.search(r"[壹贰叁肆伍陆柒捌玖零拾佰仟一二三四五六七八九十百千万亿]", s) and not re.search(r"\d", s):
            v = cn_to_num(s)
            print(f"{s} = {yuan(v)} 元（再写回大写：{cn_amount(v)}）")
        else:
            v = parse_money(s)
            print(f"{yuan(v)} 元 = 人民币{cn_amount(v)}")
    return 0


# ---------- 检查别人给的合同、借条 ----------

DETECT = [("合伙", r"合伙"), ("租房", r"租赁|租金|出租人|承租人"), ("借款合同", r"借款合同|借款协议|借贷合同"),
          ("借条", r"借条|今借到|借到"), ("欠条", r"欠条|今欠"), ("收条", r"收条|今收到"),
          ("借条", r"借款|借钱|出借人|借款人|月息|年息"), ("欠条", r"欠款|欠钱")]

NEED = {
    "借条": [(r"身份证", "✘", "没写身份证号：重名、改名时很难证明是谁借的"),
           (UP_RE, "✘", "没写大写金额：只写阿拉伯数字容易被涂改"),
           (r"还款|归还|偿还|还清", "⚠", "没写什么时候还：可以随时要，但时效不好算，最好写明还款日"),
           (r"利率|利息|息|不计息|无息", "⚠", "没写利息：自然人之间视为没有利息（民法典第六百八十条），要利息就写明年利率"),
           (r"转账|现金|已收到|收到", "⚠", "没写钱怎么给的、借款人已经收到：要配合转账记录才好证明"),
           (r"签名|签字|按手印|捺印|手印|借款人[：:]", "⚠", "看不到签名的位置：要借款人亲笔签名、按手印")],
    "欠条": [(r"身份证", "✘", "没写身份证号"),
           (UP_RE, "✘", "没写大写金额"),
           (r"还款|归还|偿还|付清|还清|支付", "⚠", "没写什么时候还"),
           (r"货款|工程款|借款|工资|劳务费|租金|因", "⚠", "没写欠款原因：最好写清楚是什么钱、对应哪份合同或送货单")],
    "收条": [(UP_RE, "⚠", "没写大写金额"), (r"收到", "⚠", "没写「收到」")],
    "借款合同": [(r"身份证|统一社会信用代码", "✘", "没写身份证号或统一社会信用代码"),
             (UP_RE, "✘", "没写大写金额"),
             (r"用途", "⚠", "没写借款用途"),
             (r"期限|还款日|到期", "⚠", "没写借款期限"),
             (r"利率|利息", "⚠", "没写利息：自然人之间视为没有利息"),
             (r"逾期", "⚠", "没写逾期怎么办"),
             (r"送达|地址", "⚠", "没写送达地址：以后起诉时找不到人、寄不到文书会很麻烦"),
             (r"法院|仲裁|争议", "⚠", "没写争议怎么解决")],
    "租房": [(r"押金", "⚠", "没提押金"),
           (r"押金[^。]{0,40}(退|返还)", "⚠", "没写押金什么时候、什么条件退：最好写「退房结清后 X 日内全额无息退还，只抵扣欠费和损坏」"),
           (r"维修|修理|损坏", "⚠", "没写维修谁负责：法律规定出租人维修，可以写明报修后几天内修"),
           (r"转租", "⚠", "没写能不能转租"),
           (r"水费|电费|燃气|水电", "⚠", "没写水电燃气谁付"),
           (r"物业", "⚠", "没写物业费谁付"),
           (r"交接|清单|读数|家具|家电", "⚠", "没有交接清单：家具家电、钥匙、水电读数不写清楚，退房时容易扯皮"),
           (r"房产证|不动产权|产权证|所有权", "⚠", "没写房屋产权：签约前看房东的不动产权证原件；二房东要原房东同意转租的书面文件"),
           (r"提前|解除", "⚠", "没写提前退租、解约怎么办"),
           (r"身份证", "⚠", "没写双方身份证号")],
    "合伙": [(r"出资", "✘", "没写出资：谁出多少、什么时候到位"),
           (r"比例|分配|分红|股份|占\s*\d+(\.\d+)?\s*[%％]", "✘", "没写利润怎么分"),
           (r"亏损", "⚠", "没写亏损怎么担：没约定的按实缴出资比例，出资比例也定不了就平均担（民法典第九百七十二条）"),
           (r"执行|负责|经营管理|管理", "⚠", "没写谁管日常经营、管事的拿不拿工资"),
           (r"账", "⚠", "没写账目怎么管：专门账户、定期公布、谁都能查账"),
           (r"退伙|退出|转让", "⚠", "没写退伙：想退出时怎么结算是合伙最常见的纠纷"),
           (r"清算|解散|终止", "⚠", "没写散伙时怎么清算"),
           (r"竞业|竞争", "⚠", "没写竞业：合伙人自己另开一家同样的店怎么办")],
}

RISK = [
    ({"借条", "借款合同", "欠条"}, r"砍头|预先扣除|预扣|先扣(除)?利息|利息先扣|利息[^。]{0,8}(从|在)本金[^。]{0,4}扣|扣除[^。]{0,6}利息后|实际(到手|到账)", "✘",
     "利息从本金里预先扣：法律不允许（民法典第六百七十条），本金按实际到手的钱算"),
    ({"借条", "借款合同", "欠条"}, r"归(出借人|甲方|债权人|出借方)所有|以房抵债|以车抵债|抵债|过户给(出借人|甲方|债权人)", "⚠",
     "有「还不上就把房子 / 车子归对方」的约定：这种约定不能直接拿走财产，只能拍卖变卖后优先受偿（民法典第四百零一条）"),
    ({"借条", "借款合同", "欠条"}, r"利滚利|复利|计入本金|并入本金", "⚠", "有利滚利、复利的约定：前期利息计入本金后，合计超过四倍 LPR 的部分不受保护"),
    ({"借条", "借款合同"}, r"现金", "⚠", "用现金交付：金额大的，打官司要证明钱真的给了，最好用银行转账"),
    ({"借条", "借款合同"}, r"服务费|手续费|咨询费|管理费|保证金", "⚠", "借款另收服务费、手续费等：和利息加起来超过四倍 LPR 的部分不受保护，也可能是变相高利"),
    ({"租房"}, r"押金[^。]{0,10}(不退|不予退还|概不退还|不退还|不返还)|概不退还", "⚠",
     "有「押金不退」：相当于违约金，过高的可以请求调整；最好写明押金只抵扣欠费和损坏"),
    ({"租房"}, r"(甲方|出租人|房东)[^。]{0,12}(随时|有权)[^。]{0,8}(收回|进入|解除|涨价|调整租金)", "⚠",
     "房东可以随时收房、进屋、涨租：对承租人不利，改成具体的解约条件和提前通知天数"),
    ({"租房"}, r"(损坏|维修)[^。]{0,12}(均由|全部由|一律由)(乙方|承租人)", "⚠",
     "所有维修都由承租人负责：法律规定出租人负责维修（自然损耗、非承租人原因），承租人只负责自己弄坏的"),
    ({"合伙"}, r"保底|固定回报|固定收益|只分红不担|不承担(任何)?亏损|稳赚", "⚠",
     "有保底、固定回报、不担亏损的约定：只拿固定收益不担风险的，法院可能认定是借款而不是合伙"),
    (None, r"解释权归|最终解释权", "⚠", "有「解释权归某方」：这种条款对另一方不公平，有争议时法院不会只听一方的解释"),
]


def find_amounts(text):
    """大写金额和旁边的小写对不对得上"""
    out = []
    for m in re.finditer(UP_RE, text):
        up = cn_to_num(m[0])
        near = text[max(0, m.start() - 30):m.start()] + " " + text[m.end():m.end() + 30]
        lows = []
        for x in re.finditer(r"[¥￥]\s*([\d,]+(?:\.\d+)?)|([\d,]+(?:\.\d+)?)\s*(万)?\s*元", near):
            try:
                v = float((x[1] or x[2]).replace(",", "")) * (10000 if x[3] else 1)
            except ValueError:
                continue
            lows.append(v)
        out.append((m[0], up, lows))
    return out


RATE_RE = r"(年|月|日)?(?:化)?(?:利率|利息|息)\s*(?:为|是|按|：|:)?\s*(年|月|日|每月|每年|每日)?\s*(?:利率)?\s*(?:百分之)?(\d+(?:\.\d+)?)\s*(%|％|分|厘)"


def find_rates(text):
    out = []
    for m in re.finditer(RATE_RE, text):
        unit = (m[2] or m[1] or "").replace("每", "")
        if not unit:
            before = text[max(0, m.start() - 4):m.start()]
            unit = "月" if "月" in before else "日" if ("日" in before or "天" in before) else "年"
        v = float(m[3])
        if m[4] in ("分", "厘"):
            if unit != "月":
                continue
            v = v if m[4] == "分" else v * 0.1
        ann = v * {"年": 1, "月": 12, "日": 365}[unit]
        late = "逾期" in text[max(0, m.start() - 15):m.start() + 3]
        out.append((m[0], ann, late))
    for m in re.finditer(r"(按|每)?(日|天|月|年)\s*(千分之|万分之)(\d+(?:\.\d+)?|[一二三四五六七八九十两]+)", text):
        v = (float(m[4]) if m[4][0].isdigit() else cn_to_num(m[4])) / (10 if m[3] == "千分之" else 100)
        ann = v * {"年": 1, "月": 12, "日": 365, "天": 365}[m[2]]
        out.append((m[0], ann, "逾期" in text[max(0, m.start() - 15):m.end() + 10] or "违约金" in text[m.start():m.end() + 10]))
    for m in re.finditer(r"违约金[^。；\n]{0,20}?(\d+(?:\.\d+)?)\s*[%％]", text):
        out.append((m[0], None, float(m[1])))
    return out


def cmd_check(a):
    if a.text:
        text, name = a.text, "粘贴的文字"
    else:
        if not a.file:
            raise hk.UserError("给一个 Word / txt 文件，或者用 --text 粘贴文字")
        f = hk.need_file(a.file, ".docx", ".txt", ".md")
        text, name = hk.read_text(f), f.name
    text = re.sub(r"[ \t　]+", "", text).split("签字前核对（打印前删掉这一页）")[0]
    if len(text) < 10:
        raise hk.UserError("内容太少，看不出是什么")
    kind = norm_kind(a.type) if a.type else next((k for k, pat in DETECT if re.search(pat, text)), None)
    if not kind:
        raise hk.UserError("看不出是借条、欠条、租房合同还是合伙协议，加 --type 告诉我")
    lpr = a.lpr or LPR
    cap = lpr * 4
    res = []
    for pat, lv, msg in NEED[kind]:
        if not re.search(pat, text):
            res.append((lv, msg))
    for kinds, pat, lv, msg in RISK:
        if kinds is not None and kind not in kinds:
            continue
        for m in re.finditer(pat, text):
            if re.search(r"不得|不从|不能|禁止|不允许|不再|无权", text[max(0, m.start() - 8):m.end()]):
                continue
            res.append((lv, f"「{m[0]}」{msg}"))
            break
    if re.search(r"[＿_]{3,}", text):
        res.append(("⚠", "还有空着没填的地方（下划线），签字前填完；空白处被别人事后补写，最容易出纠纷"))
    for up, v, lows in find_amounts(text):
        if lows and all(abs(x - v) > 0.005 for x in lows):
            res.append(("✘", f"大写「{up}」是 {yuan(v)} 元，旁边的小写是 {'、'.join(yuan(x) for x in lows)} 元，对不上（以哪个为准会有争议）"))
    if kind in ("借条", "借款合同", "欠条"):
        for raw, ann, late in find_rates(text):
            if ann is None:
                continue
            if ann > cap:
                res.append(("✘", f"「{raw}」折合年利率 {num_fmt(round(ann, 2))}%，超过上限，超出的部分法院不支持"
                            + ("；逾期利息、违约金、其他费用合计也不能超过上限" if late else "") + "。" + cap_text(lpr, a.lpr is not None)))
    for raw, ann, pct in find_rates(text):
        if ann is None and pct >= 30:
            res.append(("⚠", f"「{raw}」违约金比例偏高：过分高于实际损失（一般超过损失 30%）的，可以请求法院调整（民法典第五百八十五条）"))
    if kind == "租房":
        for m in re.finditer(r"(租赁期限|租期)[^。]{0,30}?(\d+)\s*年", text):
            if int(m[2]) > 20:
                res.append(("✘", f"「{m[0]}」租期超过二十年，超过部分无效（民法典第七百零五条）"))
    if kind == "合伙":
        ps = [float(x) for x in re.findall(r"(\d+(?:\.\d+)?)\s*[%％]", " ".join(re.findall(r"(?:比例|分配|分红)[^。]{0,80}", text)))]
        if not ps:
            ps = [float(x) for x in re.findall(r"占\s*(\d+(?:\.\d+)?)\s*[%％]", text)]
        if len(ps) >= 2 and abs(sum(ps) - 100) > 0.01 and sum(ps) < 200:
            res.append(("⚠", f"分配比例里的百分数加起来是 {num_fmt(sum(ps))}%，核对一下是不是 100%"))
    seen, uniq = set(), []
    for lv, msg in res:
        if msg not in seen:
            seen.add(msg)
            uniq.append((lv, msg))
    order = {"✘": 0, "⚠": 1}
    uniq.sort(key=lambda x: order.get(x[0], 2))
    print(f"检查 {name}（按{TITLE[kind].replace('　', '')}看）：")
    if not uniq:
        print("  没发现明显的问题。")
    for lv, msg in uniq:
        print(f"{lv} {msg}")
    print(f"\n✘ 要改，⚠ 留意。这是按关键词和常见的坑查的，查不出写得含糊、前后矛盾的地方。要按模板重写，跑 draft {kind}。")
    print(DISCLAIM)
    return 0


def cmd_laws(a):
    for k, t in LAWS:
        print(f"· {k}：{t}")
    print(f"\n利率上限：{cap_text(a.lpr or LPR, a.lpr is not None)}。")
    print("法条是摘要，原文以国家法律法规数据库为准。" + DISCLAIM)
    return 0


def doctor():
    import docx
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}")
    print("这个技能在本机运行，不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="ht.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    s.add_parser("types", help="能写哪些：借条、欠条、收条、借款合同、租房、合伙")
    c = s.add_parser("fields", help="某个模板要填什么；--out 出填写单")
    c.add_argument("kind")
    c.add_argument("--out")
    c = s.add_parser("draft", help="按填好的信息出 Word")
    c.add_argument("kind")
    c.add_argument("--set", nargs="+", metavar="名称=内容")
    c.add_argument("--data", help="填写单 .txt 或 .json")
    c.add_argument("--lpr", type=float, help="签约当月的一年期 LPR（%），默认 3.0")
    c.add_argument("--strict", action="store_true", help=argparse.SUPPRESS)
    c.add_argument("--out")
    c = s.add_parser("amount", help="金额大写 ↔ 小写")
    c.add_argument("values", nargs="+")
    c = s.add_parser("check", help="检查别人给的借条、合同")
    c.add_argument("file", nargs="?")
    c.add_argument("--text", help="直接粘贴文字")
    c.add_argument("--type")
    c.add_argument("--lpr", type=float)
    c = s.add_parser("laws", help="用到的法条摘要、利率上限")
    c.add_argument("--lpr", type=float)
    return hk.run(p, {"types": cmd_types, "fields": cmd_fields, "draft": cmd_draft, "amount": cmd_amount, "check": cmd_check, "laws": cmd_laws}, argv)


if __name__ == "__main__":
    sys.exit(main())
