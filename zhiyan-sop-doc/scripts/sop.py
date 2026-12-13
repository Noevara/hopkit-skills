"""作业指导书（SOP）生成：读工序步骤表（工位、步骤号、操作内容、要点/参数、工具/物料、安全注意、
图示占位说明、异常处理），用 python-docx 排一份规范的 SOP Word——封面（文件编号、版本、生效日期、
编制/审核/批准）、版本修订记录、目的/适用范围/职责、术语、作业步骤表（每步一行，图示列留框写「图 N：说明」，
超过一页自动重复表头）、关键控制点、异常处理、安全与环保注意、附记录表；同时出步骤检查表.xlsx 和图示清单.md。
步骤号和文件编号自动编，查操作内容空、要点空、编号重复、跳号。全部在本机跑，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
from datetime import date, datetime
from pathlib import Path

import hk_route as hk

DISCLAIM = ("SOP 只按你给的工序步骤表排，步骤内容的对不对、参数准不准要工艺和现场确认；"
            "发布前请编制、审核、批准三级签字，改动后升版本并留下修订记录。")

HEAD_FILL = "DCE6F1"
SUM_FILL = "F2F2F2"

FIELDS = ["no", "station", "action", "key", "tools", "safety", "fig", "ex", "critical"]
FIELD_CN = {"no": "步骤号", "station": "工位", "action": "操作内容", "key": "要点/参数",
            "tools": "工具/物料", "safety": "安全注意", "fig": "图示说明", "ex": "异常处理",
            "critical": "关键"}

ALIASES = {
    "no": ("步骤编号", "步骤号", "工序步骤", "步骤", "序号", "序号/步骤", "序"),
    "station": ("工位名称", "工位号", "工位", "工站", "工段", "岗位"),
    "action": ("作业内容", "操作内容", "作业步骤", "操作步骤", "步骤内容", "动作", "内容", "操作"),
    "key": ("要点/参数", "关键控制点", "技术要求", "操作要点", "质量控制点", "要点", "参数", "注意事项"),
    "tools": ("工具/物料", "工装设备", "设备/工具", "工具物料", "工装", "工具", "物料", "设备"),
    "safety": ("安全注意", "安全事项", "安全要求", "安全", "防护"),
    "fig": ("图示占位说明", "图示说明", "图示", "图片说明", "示意图", "配图说明"),
    "ex": ("异常处理", "异常处置", "异常情况", "异常", "问题处理", "不良处理"),
    "critical": ("是否关键", "关键工序", "关键项", "关键"),
}

INFO_FIELDS = {
    "title": ("文件名称", "工序名称", "产品名称", "作业名称", "名称"),
    "code": ("文件编号", "编号", "文件号"),
    "version": ("版本", "版本号", "版次"),
    "date": ("生效日期", "实施日期", "发布日期"),
    "author": ("编制", "编制人", "编写"),
    "reviewer": ("审核", "审核人", "复核"),
    "approver": ("批准", "批准人", "审批"),
    "company": ("公司", "单位", "公司名称"),
    "purpose": ("目的", "编制目的"),
    "scope": ("适用范围", "范围"),
    "duty": ("职责", "职责分工"),
    "terms": ("术语", "术语和定义", "定义"),
    "control": ("受控状态", "受控"),
}

RISK_WORDS = ("切割", "焊接", "打磨", "钻孔", "冲压", "高温", "加热", "熔", "化学品", "溶剂", "酸碱",
              "用电", "带电", "高压", "吊装", "起重", "登高", "高处", "有限空间", "粉尘", "噪声",
              "危化", "易燃", "气瓶", "压力", "旋转", "夹手", "剪切")

# 中文字体候选：显示名 → 系统里可能出现的字体文件名
FONT_CANDS = [
    ("宋体", ("simsun.ttc", "simsun.ttf", "songti.ttc", "songti sc.ttf")),
    ("黑体", ("simhei.ttf", "hei.ttc", "stheiti light.ttc", "stheiti medium.ttc")),
    ("微软雅黑", ("msyh.ttc", "msyh.ttf")),
    ("PingFang SC", ("pingfang.ttc", "pingfang sc.ttf")),
    ("Noto Sans CJK SC", ("notosanscjk-regular.ttc", "notosanscjksc-regular.otf")),
]

FONT_DIRS = [
    Path("/System/Library/Fonts"),
    Path("/System/Library/Fonts/Supplemental"),
    Path("/Library/Fonts"),
    Path.home() / "Library" / "Fonts",
    Path("C:/Windows/Fonts"),
    Path("/usr/share/fonts"),
    Path("/usr/share/fonts/truetype"),
]


# ---------- 小工具 ----------

def sval(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def norm(s):
    t = str(s or "").replace("\n", "").replace("\r", "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　]", "", t).lower().replace("*", "").strip()


def dw(s):
    import unicodedata
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    k = max(0, n - dw(s))
    return (" " * k + s) if right else (s + " " * k)


def print_table(head, rows, limit=None):
    rows = rows if limit is None else rows[:limit]
    widths = [max([dw(h)] + [dw(r[i]) if i < len(r) else 0 for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, w) for h, w in zip(head, widths)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(r[i] if i < len(r) else "", w) for i, w in enumerate(widths)))


def clip(s, n):
    s = str(s or "").replace("\n", " ")
    return s if dw(s) <= n else s[: max(1, n // 2 - 1)] + "…"


def parse_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    t = sval(v)
    m = re.match(r"^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})", t)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None


# ---------- 字体 ----------

def scan_fonts():
    found = {}
    for d in FONT_DIRS:
        if not d.is_dir():
            continue
        try:
            for p in d.iterdir():
                if p.is_file() and p.suffix.lower() in (".ttf", ".ttc", ".otf"):
                    found.setdefault(p.name.lower(), p)
        except OSError:
            continue
    return found


def pick_fonts():
    """返回 (正文字体, 标题字体, 找到的字体说明列表)"""
    have = scan_fonts()
    hits = []
    for name, files in FONT_CANDS:
        path = next((have[f] for f in files if f in have), None)
        hits.append((name, path))
    body = next((n for n, p in hits if p and n in ("宋体", "PingFang SC", "Noto Sans CJK SC")), None)
    head = next((n for n, p in hits if p and n in ("黑体", "微软雅黑", "PingFang SC", "Noto Sans CJK SC")), None)
    return body or "宋体", head or "黑体", hits


# ---------- 读表 ----------

def match_field(h):
    best, bestlen = None, 0
    for fld, al in ALIASES.items():
        for a in al:
            if a in h and len(a) > bestlen:
                best, bestlen = fld, len(a)
    return best


def read_steps(f, sheet=None):
    from openpyxl import load_workbook
    wb = load_workbook(str(f), data_only=True)
    if sheet:
        ws = next((w for w in wb.worksheets if w.title == sheet), None)
        if ws is None:
            raise hk.UserError(f"没有叫「{sheet}」的工作表，现有：{'、'.join(w.title for w in wb.worksheets)}")
    else:
        best, score = None, -1
        for w in wb.worksheets:
            sc = 0
            for row in w.iter_rows(min_row=1, max_row=min(w.max_row, 10), max_col=12, values_only=True):
                cells = [norm(c) for c in row if c is not None]
                sc = max(sc, sum(1 for c in cells if match_field(c) in ("action", "key", "no")))
            if sc > score:
                best, score = w, sc
        ws = best
    rows = [[sval(c) for c in r] for r in ws.iter_rows(min_row=1, max_row=ws.max_row,
                                                       max_col=14, values_only=True)]
    hrow, cols = None, {}
    for i, r in enumerate(rows[:12]):
        m = {}
        for j, c in enumerate(r):
            fl = match_field(norm(c))
            if fl and fl not in m:
                m[fl] = j
        if "action" in m or ("no" in m and "key" in m):
            hrow, cols = i, m
            break
    if hrow is None:
        raise hk.UserError("认不出表头：工序步骤表至少要有一列「操作内容」（或「作业内容」「操作步骤」），"
                           "再把工位、要点/参数、工具/物料、安全注意、图示说明、异常处理各放一列")

    steps, skipped = [], 0
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        get = lambda k: (r[cols[k]] if k in cols and cols[k] < len(r) else "")  # noqa: E731
        act = get("action")
        if not any(x.strip() for x in r):
            continue
        if norm(act) in ("合计", "小计", "总计", "汇总") or norm(get("station")) in ("合计", "小计", "总计"):
            skipped += 1
            continue
        critical = get("critical")
        steps.append({
            "row": i + 1,
            "no_raw": get("no"),
            "station": get("station"),
            "action": act,
            "key": get("key"),
            "tools": get("tools"),
            "safety": get("safety"),
            "fig": get("fig"),
            "ex": get("ex"),
            "critical": norm(critical) in ("是", "y", "yes", "1", "关键", "√", "★"),
        })
    if not steps:
        raise hk.UserError(f"「{ws.title}」里表头下面没有步骤行，检查一下是不是表头认错了，或者整张表是空的")
    return ws.title, steps, skipped, hrow, cols


def read_info(f, sheet="文件信息"):
    from openpyxl import load_workbook
    wb = load_workbook(str(f), data_only=True)
    ws = next((w for w in wb.worksheets if sheet in w.title), None)
    if ws is None:
        return {}
    rev = {norm(a): k for k, al in INFO_FIELDS.items() for a in al}
    got = {}
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=4, values_only=True):
        cells = list(row)
        for i, c in enumerate(cells):
            if c is None:
                continue
            k = rev.get(norm(c))
            if k and k not in got:
                val = cells[i + 1] if i + 1 < len(cells) else None
                if val not in (None, ""):
                    got[k] = sval(val)
                break
    return got


# ---------- 检查 ----------

def step_label(s):
    raw = (s.get("no_raw") or "").strip()
    if raw and raw != s.get("no"):
        return f"{s['no']}（原 {raw}）"
    return s.get("no") or "—"


def audit(steps, info=None):
    issues = []
    seen = {}
    for s in steps:
        lb = step_label(s)
        if not s["action"].strip():
            issues.append({"lv": "✘", "step": lb, "station": s["station"],
                           "what": "操作内容是空的", "how": "写清这一步做什么：动词开头，一个人看一遍就知道怎么下手"})
        if not s["key"].strip():
            issues.append({"lv": "✘", "step": lb, "station": s["station"],
                           "what": "要点/参数是空的", "how": "写清判定标准：尺寸公差、温度、时间、扭矩、数量，没有参数的写「目视无划伤」这类可判定的话"})
        if not s["station"].strip():
            issues.append({"lv": "⚠", "step": lb, "station": s["station"],
                           "what": "工位是空的", "how": "填工位号或岗位名，培训和排班要用"})
        if not s["tools"].strip():
            issues.append({"lv": "⚠", "step": lb, "station": s["station"],
                           "what": "工具/物料没填", "how": "列出这一步要用的工装、量具、物料；没有就写「无」"})
        if not s["fig"].strip():
            issues.append({"lv": "⚠", "step": lb, "station": s["station"],
                           "what": "图示说明没填", "how": "写「图 N：拍什么」，图示清单里会照着列出来；不用图的写「无需图示」"})
        if not s["safety"].strip() and any(w in s["action"] + s["key"] + s["tools"] for w in RISK_WORDS):
            issues.append({"lv": "⚠", "step": lb, "station": s["station"],
                           "what": "这一步有切割/高温/化学品/用电等风险，但安全注意是空的",
                           "how": "补防护用品、操作禁令和应急处理；确实没有风险的写「无特殊风险」"})
        if s["no_raw"].strip():
            if not re.fullmatch(r"\d+", s["no_raw"].strip()):
                issues.append({"lv": "✘", "step": lb, "station": s["station"],
                               "what": f"步骤号「{s['no_raw']}」不是数字", "how": "改成 1、2、3 这样的整数，或者留空让脚本自动编"})
            else:
                n = int(s["no_raw"])
                if n in seen:
                    issues.append({"lv": "✘", "step": lb, "station": s["station"],
                                   "what": f"步骤号和第 {seen[n]} 行重复", "how": "同号的两步要么合并，要么改成不同编号"})
                else:
                    seen[n] = s["row"]
        if s["action"].strip() and s["action"].strip() in _dup_pool(steps, s):
            issues.append({"lv": "⚠", "step": lb, "station": s["station"],
                           "what": "操作内容和另一行一模一样", "how": "确认真的是两步重复动作还是复制粘贴多了；重复的合并"})
    nums = sorted(seen)
    numeric = sum(1 for s in steps if re.fullmatch(r"\d+", s["no_raw"].strip()))
    if nums and numeric == len(steps):
        missing = [n for n in range(1, nums[-1] + 1) if n not in seen]
        if missing:
            issues.append({"lv": "⚠", "step": "、".join(str(n) for n in missing[:6]) + ("…" if len(missing) > 6 else ""),
                           "station": "",
                           "what": f"步骤号跳号：1–{nums[-1]} 里缺 {len(missing)} 个",
                           "how": "按顺序重编，或者确认是不是删步骤时没改号；跳号会让培训和追溯对不上"})
    return issues


def _dup_pool(steps, s):
    out = set()
    for o in steps:
        if o is not s and o["action"].strip() == s["action"].strip() and s["action"].strip():
            out.add(o["action"].strip())
    return out


def number_steps(steps):
    """按顺序编步骤号；原来有数字的保留，缺的补上（不重号）"""
    used = set()
    for s in steps:
        raw = s["no_raw"].strip()
        if re.fullmatch(r"\d+", raw):
            n = int(raw)
            if n not in used:
                s["no"] = str(n)
                used.add(n)
                continue
        s["no"] = ""
    nxt = 1
    for s in steps:
        if s["no"]:
            continue
        while nxt in used:
            nxt += 1
        s["no"] = str(nxt)
        used.add(nxt)
        nxt += 1
    return steps


def issue_counts(issues):
    return sum(1 for i in issues if i["lv"] == "✘"), sum(1 for i in issues if i["lv"] == "⚠")


# ---------- docx 排版 ----------

class Doc:
    def __init__(self, body="宋体", head="黑体"):
        from docx import Document
        from docx.oxml.ns import qn
        from docx.shared import Cm, Pt
        self.body, self.head = body, head
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.left_margin = Cm(2.0)
        sec.right_margin = Cm(2.0)
        st = self.d.styles["Normal"]
        st.font.name = body
        st.font.size = Pt(10.5)
        rpr = st.element.get_or_add_rPr()
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            from docx.oxml import OxmlElement
            rf = OxmlElement("w:rFonts")
            rpr.append(rf)
        rf.set(qn("w:eastAsia"), body)
        rf.set(qn("w:ascii"), "Times New Roman")
        rf.set(qn("w:hAnsi"), "Times New Roman")

    def run(self, p, text, size=10.5, font=None, bold=False, color=None):
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor
        r = p.add_run("" if text is None else str(text))
        r.font.name = "Times New Roman"
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font or self.body)
        r.font.size = Pt(size)
        r.bold = bold
        if color:
            r.font.color.rgb = RGBColor(*color)
        return r

    def p(self, text="", size=10.5, font=None, bold=False, center=False, before=0, after=3,
          color=None, indent=0):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.35
        f.space_before, f.space_after = Pt(before), Pt(after)
        if indent:
            f.left_indent = Pt(indent)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def h(self, text, size=12.5):
        q = self.p(text, size, self.head, True, before=12, after=6)
        q.paragraph_format.keep_with_next = True
        return q

    def hint(self, text):
        return self.p(text, 9, color=(120, 120, 120))

    def table(self, head, rows, widths, size=9, style="带边框", repeat=True, min_h=None):
        from docx.enum.table import WD_ALIGN_VERTICAL
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Cm, Pt
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.autofit = False
        try:
            t.style = "Table Grid"
        except KeyError:
            pass
        set_borders(t, style)
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(r):
                c = t.cell(i, j)
                c.width = Cm(widths[j])
                c.paragraphs[0].text = ""
                c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT if not hd else WD_ALIGN_PARAGRAPH.CENTER
                p = c.paragraphs[0]
                p.paragraph_format.space_before = Pt(1)
                p.paragraph_format.space_after = Pt(1)
                p.paragraph_format.line_spacing = 1.15
                self.run(p, v, size, self.head if hd else self.body, hd)
                c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER if hd else WD_ALIGN_VERTICAL.TOP
                if hd:
                    shade(c, HEAD_FILL)
            if min_h:
                t.rows[i].height = Cm(min_h)
            no_split(t.rows[i])
            if hd and repeat:
                repeat_header(t.rows[i])
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p(after=6)
        return t

    def page_break(self):
        from docx.enum.text import WD_BREAK
        self.d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    def save(self, out):
        self.d.save(str(out))


def set_borders(t, style="带边框"):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tblPr = t._tbl.tblPr
    old = tblPr.find(qn("w:tblBorders"))
    if old is not None:
        tblPr.remove(old)
    b = OxmlElement("w:tblBorders")
    grid = style == "带边框"
    for tag in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{tag}")
        on = grid or tag in ("top", "bottom", "insideH")
        el.set(qn("w:val"), "single" if on else "none")
        el.set(qn("w:sz"), "6" if on else "0")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "7F7F7F" if on else "auto")
        b.append(el)
    look = tblPr.find(qn("w:tblLook"))
    if look is not None:
        look.addprevious(b)
    else:
        tblPr.append(b)


def shade(cell, color):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tcPr = cell._tc.get_or_add_tcPr()
    old = tcPr.find(qn("w:shd"))
    if old is not None:
        tcPr.remove(old)
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear")
    sh.set(qn("w:color"), "auto")
    sh.set(qn("w:fill"), color)
    tcPr.append(sh)


def repeat_header(row):
    """表格跨页时重复表头"""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true")
    trPr.append(el)


def no_split(row):
    """一行不跨页拆开"""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:cantSplit")
    el.set(qn("w:val"), "true")
    trPr.append(el)


def footer(d, code, title):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt
    sec = d.d.sections[0]
    p = sec.footer.paragraphs[0]
    p.text = ""
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    def run(text):
        r = p.add_run(text)
        r.font.size = Pt(8)
        try:
            r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
        except Exception:  # noqa: BLE001
            pass

    run(f"{code}　{title}　第 ")
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = "1"
    r.append(t)
    fld.append(r)
    p._p.append(fld)
    run(" 页")


def header_note(d, code, title):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor
    sec = d.d.sections[0]
    p = sec.header.paragraphs[0]
    p.text = ""
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = p.add_run(f"{title}　{code}")
    r.font.size = Pt(8.5)
    r.font.color.rgb = RGBColor(0x66, 0x66, 0x66)
    r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")


# ---------- 生成 SOP ----------

def docx_sop(out, meta, steps, issues, info, body_font, head_font, style):
    from docx.shared import Cm, Pt
    d = Doc(body_font, head_font)
    footer(d, meta["code"], meta["title"])
    header_note(d, meta["code"], meta["title"])

    # 封面上方留白
    for _ in range(4):
        d.p(after=0)
    d.p("作　业　指　导　书", 12, head_font, False, center=True, after=4, color=(110, 110, 110))
    d.p("STANDARD OPERATING PROCEDURE", 8, head_font, False, center=True, after=24, color=(140, 140, 140))
    d.p(meta["title"], 24, head_font, True, center=True, after=8)
    if meta.get("subtitle"):
        d.p(meta["subtitle"], 11, body_font, False, center=True, after=30, color=(90, 90, 90))
    else:
        d.p(after=24)

    cover = [
        ["文件编号", meta["code"], "版本", meta["version"]],
        ["生效日期", meta["date"], "受控状态", meta.get("control") or "受控"],
        ["编制", meta.get("author") or "", "日期", ""],
        ["审核", meta.get("reviewer") or "", "日期", ""],
        ["批准", meta.get("approver") or "", "日期", ""],
    ]
    t = d.table(["项目", "内容", "项目", "内容"], cover, [2.6, 5.4, 3.0, 6.0], 10, style, repeat=False, min_h=1.0)
    for i in range(len(cover) + 1):
        for j in (0, 2):
            shade(t.cell(i, j), HEAD_FILL)

    d.p(after=10)
    d.p(f"本文件共 {len(steps)} 个作业步骤，{len(meta['sections'])} 个章节；"
        f"发布前须经编制、审核、批准三级签字，修改须升版本并填写修订记录。", 9, center=True, color=(120, 120, 120))
    d.page_break()

    # 版本修订记录
    d.h("版本修订记录")
    rev = info.get("rev_rows") or [["A/0", meta["date"], "首次发布", meta.get("author") or "",
                                    meta.get("reviewer") or "", meta.get("approver") or ""]]
    d.table(["版本", "修订日期", "修订内容", "编制", "审核", "批准"], rev,
            [1.8, 2.6, 6.4, 2.0, 2.0, 2.0], 9, style)
    d.p("说明：每次修订升一位版本号（如 A/0 → A/1，重大改版升 B/0），修订内容写清改了哪几步。",
        8.5, color=(120, 120, 120))

    # 1 目的
    d.h("1　目的")
    d.p(meta["purpose"])

    # 2 适用范围
    d.h("2　适用范围")
    d.p(meta["scope"])

    # 3 职责
    d.h("3　职责")
    d.table(["岗位", "职责"], meta["duty"], [3.6, 13.4], 9.5, style)

    # 4 术语
    d.h("4　术语和定义")
    d.table(["术语", "说明"], meta["terms"], [4.0, 13.0], 9.5, style)

    # 5 作业步骤
    d.h("5　作业步骤")
    d.p(f"下表按工序顺序列出 {len(steps)} 个步骤。图示列已留出位置，按「图示清单.md」拍照后粘贴到对应格子；"
        f"表格跨页时表头自动重复。", 9, color=(120, 120, 120))
    rows = []
    for i, s in enumerate(steps, 1):
        fig = s["fig"].strip()
        cap = f"图 {i}：{fig}" if fig and norm(fig) not in ("无需图示", "无") else (f"图 {i}：待补" if not fig else f"图 {i}：无需图示")
        rows.append([s["no"], s["station"], s["action"], s["key"], s["tools"], s["safety"], cap])
    d.table(["步骤", "工位", "操作内容", "要点 / 参数", "工具 / 物料", "安全注意", "图示"],
            rows, [1.1, 1.9, 3.9, 3.3, 2.1, 2.0, 2.7], 8.5, style, repeat=True, min_h=1.6)

    # 6 关键控制点
    d.h("6　关键控制点")
    kc = []
    for s in steps:
        k = s["key"]
        if not k.strip():
            continue
        if s["critical"] or re.search(r"\d", k) or any(w in k for w in ("关键", "必须", "不得", "禁止", "≤", "≥")):
            kc.append([s["no"], s["station"], clip(k, 60),
                       "全检" if s["critical"] else "首件 + 巡检"])
    if kc:
        d.p("下列步骤的要点带参数或判定要求，是过程控制的关键点，检验记录要留着：", 9, color=(120, 120, 120))
        d.table(["步骤", "工位", "控制点 / 判定要求", "监控方式"], kc, [1.4, 2.6, 10.0, 3.0], 9, style)
    else:
        d.p("本工序没有填带参数的要点，关键控制点待工艺补充。")

    # 7 异常处理
    d.h("7　异常处理")
    ex = [[s["no"], s["station"], s["ex"]] for s in steps if s["ex"].strip()]
    if ex:
        d.p("出现下列情况按对应办法处理，处理不了的停机上报班组长，并在记录表里写明：", 9, color=(120, 120, 120))
        d.table(["步骤", "工位", "异常现象与处理"], ex, [1.4, 2.6, 13.0], 9, style)
    else:
        d.p("步骤表里没有填异常处理。建议按「现象 → 可能原因 → 处理办法 → 上报对象」补一遍，"
            "尤其是设备报警、尺寸超差、来料不良这三类。")

    # 8 安全与环保
    d.h("8　安全与环保注意事项")
    d.p("8.1　通用要求", 10, bold=True, after=2)
    for i, t in enumerate([
        "作业前确认设备安全防护装置齐全有效，急停按钮位置清楚；穿戴本工序规定的劳保用品。",
        "设备运行中不得将手伸入运动部件区域，清理、调整、换模必须先停机断电。",
        "发现异常声音、异味、冒烟、漏液，立即停机、断电、上报，不自行拆修。",
        "危化品按 MSDS 使用，容器随手盖好，废液、废料分类投放到指定容器，不倒入下水道。",
    ], 1):
        d.p(f"（{i}）{t}", indent=8)
    d.p("8.2　本工序的特殊注意", 10, bold=True, before=4, after=2)
    seen = []
    for s in steps:
        if s["safety"].strip() and s["safety"].strip() not in seen:
            seen.append(s["safety"].strip())
            d.p(f"· 步骤 {s['no']}（{s['station'] or '未填工位'}）：{s['safety']}", indent=8)
    if not seen:
        d.p("· 步骤表里没有填安全注意，请按本工序的实际风险补充（防护用品、禁止动作、应急处理）。", indent=8)

    # 9 记录
    d.h("9　相关记录")
    d.p("作业过程中填写下列记录，保存期限按公司文件控制程序执行：")
    rec_head = ["序号", "日期", "班次", "产品 / 批次", "操作人", "首件确认", "过程记录", "异常", "班组长"]
    rec_rows = [[str(i), "", "", "", "", "", "", "", ""] for i in range(1, 7)]
    d.table(rec_head, rec_rows, [1.0, 1.8, 1.3, 2.6, 2.0, 1.8, 3.6, 1.6, 1.3], 9, style, min_h=0.9)

    d.p()
    d.hint(DISCLAIM)
    d.save(out)


def check_xlsx(out, steps, issues, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B4B4B4")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    wrap = Alignment(vertical="top", wrap_text=True)

    def head(ws, hs, widths, row=1):
        from openpyxl.utils import get_column_letter
        for j, h in enumerate(hs, 1):
            c = ws.cell(row, j, h)
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="DCE6F1")
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = box
            ws.column_dimensions[get_column_letter(j)].width = widths[j - 1]
        ws.row_dimensions[row].height = 26

    wb = Workbook()
    ws = wb.active
    ws.title = "步骤清单"
    ws["A1"] = f"{meta['title']}（{meta['code']} {meta['version']}）作业步骤清单"
    ws["A1"].font = Font(bold=True, size=13)
    head(ws, ["步骤", "工位", "操作内容", "要点/参数", "工具/物料", "安全注意", "图示说明", "异常处理",
              "关键", "完整度"], [7, 12, 34, 30, 18, 20, 18, 24, 6, 10], row=2)
    r = 3
    for s in steps:
        lack = [FIELD_CN[k] for k in ("action", "key", "station", "tools", "safety", "fig", "ex") if not s[k].strip()]
        for j, v in enumerate([s["no"], s["station"], s["action"], s["key"], s["tools"], s["safety"],
                               s["fig"], s["ex"], "是" if s["critical"] else "", "缺：" + "、".join(lack) if lack else "齐"], 1):
            c = ws.cell(r, j, v)
            c.alignment = wrap
            c.border = box
        if lack:
            ws.cell(r, 10).fill = PatternFill("solid", fgColor="FFF2CC")
        r += 1
    ws.freeze_panes = "A3"

    ws = wb.create_sheet("问题清单")
    ws["A1"] = f"共 {len(steps)} 个步骤，问题 {len(issues)} 条"
    ws["A1"].font = Font(bold=True, size=13)
    head(ws, ["级别", "步骤", "工位", "问题", "怎么改"], [7, 10, 14, 44, 60], row=2)
    r = 3
    for i in issues:
        for j, v in enumerate([i["lv"], i["step"], i["station"], i["what"], i["how"]], 1):
            c = ws.cell(r, j, v)
            c.alignment = wrap
            c.border = box
            if i["lv"] == "✘" and j == 1:
                c.fill = PatternFill("solid", fgColor="FCE4E4")
        r += 1
    if not issues:
        ws.cell(3, 1, "没查出问题：操作内容、要点、编号都对得上。")

    ws = wb.create_sheet("文件信息")
    head(ws, ["项目", "内容"], [20, 70])
    rows = [["文件名称", meta["title"]], ["文件编号", meta["code"]], ["版本", meta["version"]],
            ["生效日期", meta["date"]], ["编制", meta.get("author") or ""], ["审核", meta.get("reviewer") or ""],
            ["批准", meta.get("approver") or ""], ["步骤数", len(steps)], ["版式", meta["style"]],
            ["正文字体", meta["body_font"]], ["标题字体", meta["head_font"]]]
    for i, row in enumerate(rows, 2):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            c.border = box
            c.alignment = wrap
    wb.save(str(out))


def fig_md(steps, meta):
    L = []
    L.append(f"# 图示清单 · {meta['title']}")
    L.append("")
    L.append(f"{meta['code']}（版本 {meta['version']}），共 {len(steps)} 个步骤，"
             f"需要 {sum(1 for s in steps if s['fig'].strip() and norm(s['fig']) not in ('无需图示', '无'))} 张图。")
    L.append("")
    L.append("按这张表拍完照，直接粘到 SOP 第 5 章对应步骤的「图示」格里，图注已经写好了（图 N：说明），不用改。")
    L.append("")
    L.append("| 图号 | 步骤 | 工位 | 拍什么 | 拍摄要点 |")
    L.append("|---|---|---|---|---|")
    for i, s in enumerate(steps, 1):
        what = s["fig"].strip()
        if not what:
            what = "（没填图示说明，建议拍这一步的动作和成品）"
        elif norm(what) in ("无需图示", "无"):
            what = "无需图示"
        tip = []
        if s["tools"].strip():
            tip.append(f"画面里带上 {clip(s['tools'], 20)}")
        if s["key"].strip():
            tip.append("关键部位/量具读数要清楚")
        if s["safety"].strip():
            tip.append("防护用品要拍进去")
        L.append(f"| 图 {i} | {s['no']} | {s['station'] or '—'} | {what} | {'；'.join(tip) or '横拍，光线均匀'} |")
    L.append("")
    L.append("## 拍摄注意")
    L.append("")
    for t in ["手机横拍，一张图只讲一个动作，别把好几个工位拍进一张。",
              "关键尺寸、仪表读数、量具刻度要能看清，必要时补一张特写。",
              "背景干净，手和工具不要挡住关键部位；涉及保密的产品先确认能不能拍。",
              "图片宽度建议 1200 像素以上，粘进 Word 后缩到图示格大小仍然清楚。",
              "不用图的步骤（纯文字确认、系统录入）在图示格里保留「无需图示」，不要空着。"]:
        L.append(f"- {t}")
    L.append("")
    L.append("## 还没填图示说明的步骤")
    L.append("")
    rows = [s for s in steps if not s["fig"].strip()]
    if rows:
        for s in rows:
            L.append(f"- 步骤 {s['no']}（{s['station'] or '未填工位'}）：{clip(s['action'], 30)}")
    else:
        L.append("- 没有，每个步骤都写了图示说明。")
    L.append("")
    L.append(f"> {DISCLAIM}")
    return "\n".join(L)


def collect_terms(text, steps):
    out = []
    for line in re.split(r"[\n；;]", text or ""):
        line = line.strip()
        if not line:
            continue
        m = re.match(r"^(.{1,20}?)[：:]\s*(.+)$", line)
        if m:
            out.append([m.group(1).strip(), m.group(2).strip()])
    if not out:
        kws = []
        for s in steps:
            for w in re.findall(r"[\u4e00-\u9fa5]{2,6}", s["key"]):
                if w in ("关键", "参数", "要求", "确认", "检查"):
                    kws.append(w)
        out = [["SOP", "标准作业指导书，本文件。"],
               ["首件确认", "每班或每批开始加工的第一件，检验合格后才能批量生产。"],
               ["关键控制点", "带参数或判定要求的步骤，检验记录须保存。"]]
        if kws:
            out.append(["本工序常用词", "、".join(dict.fromkeys(kws[:8]))])
    return out


def build_meta(info, steps, a):
    today = parse_date(getattr(a, "date", None)) if getattr(a, "date", None) else date.today()
    if getattr(a, "date", None) and today is None:
        raise hk.UserError("--date 要写成 2026-11-01 这样")
    title = getattr(a, "title", None) or info.get("title") or "（未命名工序）"
    prefix = getattr(a, "prefix", None) or "WI"
    code = getattr(a, "code", None) or info.get("code") or f"{prefix}-001"
    version = getattr(a, "version", None) or info.get("version") or "A/0"
    stations = list(dict.fromkeys(s["station"] for s in steps if s["station"].strip()))
    purpose = info.get("purpose") or (
        f"规范「{title}」的作业步骤、关键参数和安全注意事项，保证不同班次、不同操作者做出来的产品一致，"
        f"并为培训、过程审核和异常追溯提供依据。")
    scope = info.get("scope") or (
        f"适用于「{title}」的现场作业"
        + (f"，涉及工位：{'、'.join(stations)}" if stations else "")
        + f"，共 {len(steps)} 个步骤。新员工上岗培训、转岗培训和过程审核按本文件执行。")
    duty = []
    dtxt = info.get("duty")
    if dtxt:
        for line in re.split(r"[\n；;]", dtxt):
            line = line.strip()
            if not line:
                continue
            m = re.match(r"^(.{1,12}?)[：:]\s*(.+)$", line)
            if m:
                duty.append([m.group(1).strip(), m.group(2).strip()])
            else:
                duty.append(["", line])
    if not duty:
        duty = [
            ["操作者", "按本文件步骤作业，做好首件确认和自检，如实填写记录表；发现异常停机上报。"],
            ["班组长", "组织执行本文件，监督关键控制点，处理一般异常，确认交接班。"],
            ["工艺 / 技术", "编制和维护本文件，确定关键参数，处理工艺异常，参与变更评审。"],
            ["质量", "按关键控制点抽检，处理不合格品，参与首件确认和过程审核。"],
            ["设备", "保证工装设备处于完好状态，处理设备类异常。"],
        ]
    terms = collect_terms(info.get("terms"), steps)
    return {
        "title": title,
        "subtitle": info.get("company") or "",
        "code": code, "version": version,
        "date": today.strftime("%Y-%m-%d"),
        "author": getattr(a, "author", None) or info.get("author") or "",
        "reviewer": getattr(a, "reviewer", None) or info.get("reviewer") or "",
        "approver": getattr(a, "approver", None) or info.get("approver") or "",
        "control": info.get("control"),
        "purpose": purpose, "scope": scope, "duty": duty, "terms": terms,
        "sections": [1, 2, 3, 4, 5, 6, 7, 8, 9],
    }


# ---------- 命令 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm")
    sheet, steps, skipped, hrow, cols = read_steps(f, getattr(a, "sheet", None))
    steps = number_steps(steps)
    info = read_info(f)
    return f, sheet, steps, skipped, hrow, cols, info


def head_lines(f, sheet, steps, skipped, hrow, cols):
    print(f"读表：{f.name}（工作表「{sheet}」）　表头在第 {hrow + 1} 行，认出 "
          + "、".join(FIELD_CN[k] for k in FIELDS if k in cols))
    if skipped:
        print(f"跳过：{skipped} 行合计/小计")
    print(f"步骤：{len(steps)} 步，工位 "
          + ("、".join(dict.fromkeys(s["station"] for s in steps if s["station"].strip())) or "（没填）"))


def cmd_make(a):
    f, sheet, steps, skipped, hrow, cols, info = load(a)
    style = a.style or "带边框"
    if style not in ("带边框", "简洁"):
        raise hk.UserError("--style 只有两种：带边框、简洁")
    body_font, head_font, hits = pick_fonts()
    meta = build_meta(info, steps, a)
    meta["style"] = style
    meta["body_font"] = body_font
    meta["head_font"] = head_font
    issues = audit(steps, info)
    head_lines(f, sheet, steps, skipped, hrow, cols)
    print(f"文件：{meta['title']}　编号 {meta['code']}　版本 {meta['version']}　生效 {meta['date']}　版式 {style}")
    print(f"字体：正文 {body_font}，标题 {head_font}"
          + ("（系统里找到的）" if any(p for n, p in hits if n in (body_font, head_font)) else "（没找到，按 Word 默认映射）"))

    rows = [[s["no"], s["station"] or "—", clip(s["action"], 26)] for s in steps]
    print("\n步骤：")
    print_table(["步骤", "工位", "操作内容"], rows)

    nbad, nwarn = issue_counts(issues)
    if issues:
        print(f"\n检查：✘ {nbad} 条、⚠ {nwarn} 条")
        print_table(["级别", "步骤", "问题"], [[i["lv"], i["step"], clip(i["what"], 40)] for i in issues],
                    limit=8)
        if len(issues) > 8:
            print(f"  …还有 {len(issues) - 8} 条，见「步骤检查表.xlsx」的问题清单")
    else:
        print("\n检查：操作内容、要点、编号都齐。")

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    docx = hk.new_path(outdir / "SOP.docx")
    xlsx = hk.new_path(outdir / "步骤检查表.xlsx")
    md = hk.new_path(outdir / "图示清单.md")
    docx_sop(docx, meta, steps, issues, info, body_font, head_font, style)
    check_xlsx(xlsx, steps, issues, meta)
    md.write_text(fig_md(steps, meta), encoding="utf-8")

    print("\n已生成：")
    print(f"  {docx}（封面 + 修订记录 + 9 章，步骤表 {len(steps)} 行，跨页自动重复表头）")
    print(f"  {xlsx}（步骤清单、问题清单、文件信息）")
    print(f"  {md}（每张图该拍什么）")
    print("\n下一步：按图示清单拍照粘进图示格，把编制/审核/批准签字补上，再走文件受控流程。")
    if nbad:
        print("✘ 的几条先改：操作内容或要点空着，培训和执行都会出岔子。")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    f, sheet, steps, skipped, hrow, cols, info = load(a)
    head_lines(f, sheet, steps, skipped, hrow, cols)
    issues = audit(steps, info)
    print()
    if not issues:
        print("没查出问题：操作内容、要点、编号、工位都对得上。")
        return 0
    print_table(["级别", "步骤", "工位", "问题", "怎么改"], [[i["lv"], i["step"], i["station"],
                                                       clip(i["what"], 34), clip(i["how"], 46)] for i in issues])
    nbad, nwarn = issue_counts(issues)
    print(f"\n汇总：✘ {nbad} 条必须改，⚠ {nwarn} 条留意")
    if nbad:
        print("✘ 的先补：操作内容空、要点空、编号重复，这三样会让 SOP 没法照着干。")
    else:
        print("只有提醒项：不影响出文件，补齐了培训和审核更顺。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    wb = Workbook()

    ws = wb.active
    ws.title = "工序步骤"
    head = ["工位", "步骤号", "操作内容", "要点/参数", "工具/物料", "安全注意", "图示说明", "异常处理", "关键"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    rows = [
        ["OP10 上料", 1, "核对工单与物料批次，按定位销装入工件",
         "批次号与工单一致；工件贴平，无翘起", "工装底板、定位销", "戴防割手套", "工件装入定位销的照片", "装不进去先查毛刺，不硬压", "是"],
        ["OP20 点胶", 2, "沿周圈点胶，胶路连续不断",
         "胶量 0.8–1.2 g；胶路宽度 1.5±0.3 mm", "点胶机、胶管、电子秤", "胶水避光存放，沾到皮肤立即清洗",
         "点胶头和胶路特写", "断胶或胶量超差：停机擦胶嘴，废件隔离", "是"],
        ["OP30 装配", 3, "盖板对准定位销压合到位",
         "压合后四周间隙 ≤0.2 mm，无翘边", "压合治具、塞尺", "手不要放在压合面内", "压合后的四角间隙", "压不实：检查定位销有无异物", ""],
        ["OP40 锁螺丝", 4, "按对角顺序锁 4 颗 M3 螺丝",
         "扭矩 0.6±0.05 N·m，对角分两次拧紧", "电批、M3 螺丝、扭矩计", "电批反转时握稳", "电批读数和螺丝位置", "滑牙：更换螺丝，检查螺柱是否损伤", "是"],
        ["OP50 检验", 5, "外观全检，关键尺寸抽检",
         "无划伤、无脏污、无溢胶；尺寸 120±0.2 mm", "卡尺、放大镜、限度样品", "无特殊风险", "限度样品对比照片", "超差件贴红标隔离，上报质量", "是"],
        ["OP60 包装", 6, "装入吸塑盘，贴标签后装箱",
         "每盘 20 件，标签信息与工单一致", "吸塑盘、标签打印机", "搬运时轻放，防止跌落", "装箱和标签样式", "标签打错：整箱返工重贴", ""],
    ]
    for i, row in enumerate(rows, 2):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=True)
    for j, w in enumerate([12, 8, 34, 30, 20, 20, 20, 30, 6], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    ws = wb.create_sheet("文件信息")
    ws.append(["项目", "内容"])
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
    info = [
        ("文件名称", "上盖总装作业指导书"),
        ("公司", "示例精密制造有限公司"),
        ("文件编号", ""),
        ("版本", "A/0"),
        ("编制", ""),
        ("审核", ""),
        ("批准", ""),
        ("目的", "规范上盖总装的点胶、压合、锁螺丝和检验作业，保证装配一致性和气密性。"),
        ("适用范围", "适用于上盖总装工段 OP10–OP60 六个工位，新员工上岗培训和过程审核按本文件执行。"),
        ("职责", "操作者：按步骤作业并自检；班组长：监督关键控制点；工艺：维护参数；质量：抽检和判定。"),
        ("术语", "点胶：沿周圈涂布密封胶；压合：盖板压到位；滑牙：螺纹被拧坏"),
    ]
    for row in info:
        ws.append(list(row))
    for j, w in enumerate([14, 80], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    xlsx = hk.new_path(outdir / "工序步骤.xlsx")
    wb.save(str(xlsx))
    print(f"已存：{xlsx}（两张表：工序步骤 6 步 / 文件信息）")
    print("示例是一个上盖总装工序：上料 → 点胶 → 装配 → 锁螺丝 → 检验 → 包装，")
    print("带 4 个关键控制点（有扭矩和胶量参数），两条异常处理，一条「无特殊风险」的安全注意。")
    print("\n接着跑：make 工序步骤.xlsx　→　check 工序步骤.xlsx")
    return 0


def doctor():
    import platform
    print(f"Python {sys.version.split()[0]}（{platform.system()} {platform.release()}）")
    ok = True
    try:
        import openpyxl
        from openpyxl import Workbook
        Workbook()
        print(f"openpyxl {openpyxl.__version__}：能读工序步骤表，能写检查表")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        from docx import Document
        Document()
        print(f"python-docx {getattr(docx, '__version__', '已装')}：能生成 SOP Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    except Exception as e:  # noqa: BLE001
        ok = False
        print(f"python-docx 能 import 但写不了：{e}")
    body, head, hits = pick_fonts()
    print("中文字体：")
    for name, p in hits:
        print(f"  {'✔' if p else '·'} {name}" + (f"　{p}" if p else "　没找到"))
    print(f"  → 正文用 {body}，标题用 {head}（没找到的字体 Word 会自动替换，不影响排版）")
    try:
        import importlib
        m = importlib.import_module("hk_route")
        mod = Path(getattr(m, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(m, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺东西，先按上面的提示处理。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="sop.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.ROOT = Path(__file__).resolve().parent.parent   # find / list 读同目录的 references/routes.json
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("make", help="生成 SOP.docx、步骤检查表.xlsx、图示清单.md")
    c.add_argument("file")
    c.add_argument("--style", default="带边框", help="版式：带边框（默认）或 简洁（只有横线）")
    c.add_argument("--prefix", default="WI", help="文件编号前缀，默认 WI，编出来是 WI-001")
    c.add_argument("--code", help="直接指定完整文件编号，比如 QMS-WI-203")
    c.add_argument("--version", help="版本号，默认 A/0")
    c.add_argument("--date", help="生效日期，写成 2026-11-01（默认今天）")
    c.add_argument("--title", help="文件名称（默认取表里的「文件名称」或工序名）")
    c.add_argument("--author", help="编制人")
    c.add_argument("--reviewer", help="审核人")
    c.add_argument("--approver", help="批准人")
    c.add_argument("--sheet", help="指定工作表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="查步骤缺项：操作内容空、要点空、编号重复、跳号")
    c.add_argument("file")
    c.add_argument("--sheet")

    c = s.add_parser("sample", help="造一份示例工序步骤表（6 步，含关键控制点和异常处理）")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")

    return hk.run(p, {"make": cmd_make, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
