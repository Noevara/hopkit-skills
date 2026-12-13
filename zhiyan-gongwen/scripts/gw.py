"""公文排版·机关公文格式：读 Word(.docx) 或 txt 公文草稿，认出标题、主送机关、正文（含三级
标题）、附件说明、发文机关署名、成文日期、附注、版记，按 GB/T 9704-2012 排成规范公文，另查
版式硬伤（标题过长、缺主送机关、正文口语、层次序号跳级、成文日期格式、附件对不上、落款与
标题单位不一致），出「规范公文.docx」和「公文格式检查表.xlsx」。全部在本机做，不联网、
不调模型、不读用户没指定的目录。"""
from __future__ import annotations

import argparse
import difflib
import platform
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path

import hk_route as hk

TYPES = ("通知", "请示", "报告", "函", "纪要")

FONT_TITLE = "方正小标宋简体"
FONT_BODY = "仿宋_GB2312"
FONT_H1 = "黑体"
FONT_H2 = "楷体_GB2312"
FONT_NUM = "宋体"
FONT_LATIN = "Times New Roman"

SIZE_TITLE = 22.0   # 二号
SIZE_BODY = 16.0    # 三号
SIZE_RECORD = 14.0  # 四号
SIZE_PAGE = 14.0    # 四号

LINE_BODY = 28.0    # 正文固定行距 28 磅
LINE_TITLE = 33.0

ORG_WORDS = ("局", "委", "办", "厅", "部", "公司", "集团", "中心", "院", "校", "所", "处", "科",
             "室", "站", "队", "会", "政府", "单位", "部门", "街道", "镇", "乡", "村", "社区",
             "银行", "社", "馆", "署", "司", "组", "机关", "系统")

SIG_SUFFIX = ("局", "委", "办公室", "办", "厅", "部", "公司", "集团", "中心", "院", "校", "所",
              "处", "科", "室", "站", "队", "会", "政府", "银行", "社", "馆", "署", "司", "组",
              "委员会", "管委会", "指挥部", "领导小组", "工会", "团委")

RECORD_KEYS = ("抄送", "印发机关", "印发日期", "主题词", "分送")

COLLOQUIAL = ("我们", "你们", "咱们", "大家", "啥", "咋", "搞", "弄", "挺好", "差不多", "反正",
              "其实", "的话", "赶紧", "马上", "随便", "人家", "老是", "不太", "好不好", "行不行",
              "没问题", "搞定", "一下子", "什么的", "之类")

ENDINGS = {
    "通知": ("特此通知", "请遵照执行", "请认真贯彻执行", "请抓好落实", "请贯彻执行"),
    "请示": ("妥否，请批示", "妥否，请批复", "请批示", "请批复", "以上请示"),
    "报告": ("特此报告", "以上报告", "请审阅"),
    "函": ("专此函达", "特此函告", "请予函复", "请予支持", "此复", "盼复"),
    "纪要": (),
}

END_ADVICE = {
    "通知": "结尾另起一段写「特此通知。」",
    "请示": "结尾另起一段写「妥否，请批示。」，请示只写一件事、只主送一个机关",
    "报告": "结尾另起一段写「特此报告。」，报告里不提请示事项",
    "函": "结尾另起一段写「专此函达。」或「请予函复。」",
    "纪要": "纪要不用结束语，写完议定事项即可",
}

CN_DIGITS = {"〇": 0, "零": 0, "○": 0, "一": 1, "二": 2, "三": 3, "四": 4, "五": 5,
             "六": 6, "七": 7, "八": 8, "九": 9}

DATE_CN = re.compile(r"([〇零○一二三四五六七八九]{4})\s*年\s*([一二三四五六七八九十]{1,3})\s*月"
                     r"\s*([一二三四五六七八九十]{1,3})\s*日")
DATE_ARAB = re.compile(r"(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日")
DATE_SEP = re.compile(r"(\d{4})\s*[./\-]\s*(\d{1,2})\s*[./\-]\s*(\d{1,2})")
H1_RE = re.compile(r"^([一二三四五六七八九十]+)、\s*(.*)$")
H2_RE = re.compile(r"^[（(]([一二三四五六七八九十]+)[）)]\s*(.*)$")
H3_RE = re.compile(r"^(\d{1,2})[.．](?!\d)\s*(.*)$")
H3BAD_RE = re.compile(r"^(\d{1,2})、\s*(.*)$")


@dataclass
class Item:
    kind: str
    text: str


@dataclass
class Parsed:
    name: str
    source: str
    title: str = ""
    addressee: str = ""
    body: list = field(default_factory=list)
    attach_lines: list = field(default_factory=list)
    attach_names: list = field(default_factory=list)
    signature: str = ""
    date: str = ""
    note: str = ""
    record: list = field(default_factory=list)
    ws_count: int = 0

    def body_text(self) -> str:
        return "\n".join(t for _, t in self.body)


# ---------------------------------------------------------------- 读取

def normalize(s: str) -> str:
    s = s.replace("　", " ").replace("\xa0", " ")
    s = re.sub(r"[ \t]+", " ", s)
    return s.strip()


def docx_east_font(run) -> str:
    from docx.oxml.ns import qn
    rPr = run._element.rPr
    if rPr is not None:
        rf = rPr.find(qn("w:rFonts"))
        if rf is not None:
            v = rf.get(qn("w:eastAsia"))
            if v:
                return v
    return run.font.name or ""


def docx_style(path: Path) -> dict:
    from docx import Document
    d = Document(str(path))
    info = {"margins": None, "font": "", "size": None, "line": None, "indent": None,
            "page": False, "title_font": "", "title_size": None}
    try:
        sec = d.sections[0]
        info["margins"] = tuple(round(x.cm, 2) if x is not None else 0.0
                                for x in (sec.top_margin, sec.bottom_margin,
                                          sec.left_margin, sec.right_margin))
    except (IndexError, AttributeError):
        pass
    paras = [x for x in d.paragraphs if x.text.strip()]
    if paras and paras[0].runs:
        r = paras[0].runs[0]
        info["title_font"] = docx_east_font(r)
        info["title_size"] = r.font.size.pt if r.font.size is not None else None
    # 正文取段落最多的那种字体字号（标题、落款不参与）
    cands = [x for x in paras[1:] if len(x.text.strip()) >= 15 and x.runs]
    if not cands:
        cands = [x for x in paras if len(x.text.strip()) >= 15 and x.runs]
    if cands:
        score = {}
        for para in cands:
            r = para.runs[0]
            key = (docx_east_font(r), r.font.size.pt if r.font.size is not None else None)
            score[key] = score.get(key, 0) + 1
        key = max(score, key=score.get)
        info["font"], info["size"] = key
        seen = {}
        for para in cands:
            r = para.runs[0]
            if (docx_east_font(r),
                    r.font.size.pt if r.font.size is not None else None) != key:
                continue
            pf = para.paragraph_format
            ls = pf.line_spacing
            line = round(ls.pt, 1) if hasattr(ls, "pt") else (round(ls, 2) if ls else None)
            fi = pf.first_line_indent
            indent = round(fi.pt, 1) if fi is not None else 0.0
            seen[(line, indent)] = seen.get((line, indent), 0) + 1
        if seen:
            info["line"], info["indent"] = max(seen, key=seen.get)
    try:
        for s in d.sections:
            for hf in (s.footer, s.even_page_footer):
                if "PAGE" in hf._element.xml and "fldChar" in hf._element.xml:
                    info["page"] = True
    except (AttributeError, ValueError):
        pass
    return info


def read_docx(path: Path):
    from docx import Document
    d = Document(str(path))
    lines = [p.text for p in d.paragraphs if p.text.strip()]
    return lines, docx_style(path), len(d.tables)


def load_file(p: Path):
    if p.suffix.lower() == ".docx":
        lines, style, ntables = read_docx(p)
        src = "docx"
    else:
        lines = hk.read_text(p).splitlines()
        style, ntables, src = None, 0, "txt"
    if not any(x.strip() for x in lines):
        raise hk.UserError(f"{p.name} 里没有文字，先确认文件没选错")
    parsed = parse(lines, p.name, src)
    return parsed, style, ntables


# ---------------------------------------------------------------- 解析

def is_addressee(s: str) -> bool:
    t = s.strip()
    if not t.endswith(("：", ":")) or len(t) > 60:
        return False
    core = t[:-1].strip()
    if not core:
        return False
    if any(w in core for w in ("如下", "以下", "通知如下", "报告如下", "请示如下", "如下意见")):
        return False
    if core.startswith(("各", "全体", "所有")):
        return True
    return any(w in core for w in ORG_WORDS)


def cn2int(s: str):
    if s == "十":
        return 10
    if "十" in s:
        a, b = s.split("十", 1)
        tens = CN_DIGITS.get(a, 1) if a else 1
        ones = CN_DIGITS.get(b, 0) if b else 0
        return tens * 10 + ones
    return CN_DIGITS.get(s)


def date_info(s: str):
    t = normalize(s)
    for rx, kind in ((DATE_ARAB, "arab"), (DATE_SEP, "sep"), (DATE_CN, "cn")):
        m = rx.fullmatch(t)
        if not m:
            continue
        y, mo, dy = (cn2int(x) for x in m.groups()) if kind == "cn" else (int(x) for x in m.groups())
        if y is None or mo is None or dy is None:
            return None
        if not (1900 <= y <= 2100 and 1 <= mo <= 12 and 1 <= dy <= 31):
            return {"y": y, "m": mo, "d": dy, "raw": t, "valid": False}
        return {"y": y, "m": mo, "d": dy, "raw": t, "valid": True}
    return None


def canonical_date(info: dict) -> str:
    return f"{info['y']}年{info['m']}月{info['d']}日"


def is_signature(s: str) -> bool:
    t = s.strip()
    t = re.sub(r"[（(]盖章[）)]$", "", t).strip()
    if not (2 <= len(t) <= 34):
        return False
    if t[-1] in "。；，、！？：:":
        return False
    if t.startswith(("附件", "抄送", "印发", "主题词", "分送")):
        return False
    return t.endswith(SIG_SUFFIX) or ("人民政府" in t)


def is_record(s: str) -> bool:
    t = s.strip()
    if t.startswith(RECORD_KEYS):
        return True
    return bool(re.search(r"印发$", t)) and bool(re.search(r"\d{4}\s*年", t))


def is_note(s: str) -> bool:
    t = s.strip()
    if t.startswith(("附注：", "附注:")):
        return True
    return t.startswith(("（", "(")) and t.endswith(("）", ")"))


def is_attach_start(s: str) -> bool:
    return bool(re.match(r"^\s*附\s*件\s*[:：]", s)) or bool(
        re.match(r"^\s*附\s*件\s*\d+\s*[:：.]", s))


def is_attach_cont(s: str) -> bool:
    return bool(re.match(r"^\s*\d{1,2}\s*[.．、]\s*\S", s))


def parse_attach(lines) -> list:
    text = " ".join(normalize(x) for x in lines)
    text = re.sub(r"^附\s*件\s*[:：]?\s*", "", text)
    text = re.sub(r"^附\s*件\s*(\d+)\s*[:：.]\s*", r"\1.", text)
    names = []
    for part in re.split(r"\s+(?=\d{1,2}\s*[.．、])", text):
        part = part.strip()
        if not part:
            continue
        m = re.match(r"^(\d{1,2})\s*[.．、]\s*(.+)$", part)
        names.append((m.group(1), m.group(2).strip()) if m else (None, part))
    return names


def body_kind(text: str) -> str:
    if H1_RE.match(text):
        return "h1"
    if H2_RE.match(text):
        return "h2"
    if H3_RE.match(text):
        return "h3"
    if H3BAD_RE.match(text):
        return "h3bad"
    return "body"


def parse(lines, name: str, source: str) -> Parsed:
    p = Parsed(name=name, source=source)
    p.ws_count = sum(1 for x in lines if x[:1] in (" ", "　", "\t", "\xa0"))
    raw = [normalize(x) for x in lines if x.strip()]
    p.title = raw[0]
    rest = raw[1:]
    pos = 0
    if rest and is_addressee(rest[0]):
        p.addressee = rest[0]
        pos = 1
    tail = rest[pos:]

    # 版记在最后
    while tail and is_record(tail[-1]):
        p.record.insert(0, tail.pop())
    if tail and is_note(tail[-1]) and date_info(tail[-1]) is None:
        p.note = tail.pop()
    if tail and date_info(tail[-1]):
        p.date = tail.pop()
    if tail and is_signature(tail[-1]):
        p.signature = tail.pop()

    # 附件说明：从尾部往前找连续的附件块
    if tail:
        idx = None
        for i in range(len(tail) - 1, max(-1, len(tail) - 12), -1):
            if is_attach_start(tail[i]):
                idx = i
                break
        if idx is not None:
            block = tail[idx:]
            if all(is_attach_start(x) or is_attach_cont(x) for x in block):
                p.attach_lines = block
                p.attach_names = parse_attach(block)
                tail = tail[:idx]

    for text in tail:
        p.body.append((body_kind(text), text))
    return p


def infer_type(title: str) -> str:
    for t in TYPES:
        if title.rstrip("。 ").endswith(t) or f"{t}：" in title:
            return t
    for t in TYPES:
        if t in title:
            return t
    return "通知"


# ---------------------------------------------------------------- 检查

def same_org(a: str, b: str) -> bool:
    def clean(s):
        s = re.sub(r"[（(][^）)]*[）)]", "", s)
        return re.sub(r"\s+", "", s)
    a, b = clean(a), clean(b)
    if not a or not b:
        return True
    if a in b or b in a:
        return True
    return difflib.SequenceMatcher(None, a, b).ratio() >= 0.7


def title_org(title: str) -> str:
    m = re.match(r"^(.{2,40}?)(?=关于)", title)
    return m.group(1).strip() if m else ""


def sentences(text: str):
    for s in re.split(r"(?<=[。！？；])|\n", text):
        s = s.strip()
        if s:
            yield s


def check(p: Parsed, typ: str, style: dict) -> list:
    rows = []

    def add(el, lv, cur, issue, advice):
        rows.append((el, cur, issue, advice, lv))

    # 标题
    t = p.title
    n = len(t)
    if n > 60:
        add("标题", "✘", f"{n} 字：{t}",
            "太长。2 号字一行约 20 字，超过 3 行不好排",
            "压成「发文机关＋关于＋事由＋文种」，回行时词意完整、排列对称，一般不超过 3 行")
    elif n > 40:
        add("标题", "⚠", f"{n} 字：{t}", "偏长，接近 3 行",
            "能删的字删掉；回行时不要把一个词拆到两行")
    else:
        add("标题", "✔", f"{n} 字：{t}", "长度正常", "")
    bad_punct = re.findall(r"[，。；！？]", t)
    if bad_punct:
        add("标题", "⚠", "标题里有" + "、".join(dict.fromkeys(bad_punct)),
            "公文标题一般不用逗号、句号、感叹号",
            "去掉标点，用「关于……的……」结构；书名号、引号可以留")
    if typ not in t:
        add("标题", "⚠", f"标题里没有「{typ}」", f"按 {typ} 排版，但标题看不出文种",
            f"标题最后写明文种，如「……的{typ}」")

    # 主送机关
    if typ == "纪要":
        if p.addressee:
            add("主送机关", "⚠", p.addressee, "纪要一般不写主送机关",
                "删掉主送机关，发送范围写在版记的「分送」里")
        else:
            add("主送机关", "✔", "没有（纪要）", "符合", "")
    elif not p.addressee:
        add("主送机关", "✘", "没有", "缺主送机关，不知道发给谁",
            "标题下空一行、居左顶格写「各××单位：」，回行时仍顶格，最后一个机关名称后加全角冒号")
    else:
        a = p.addressee
        if not a.endswith(("：", ":")):
            add("主送机关", "⚠", a, "结尾没有冒号", "最后加全角冒号「：」")
        else:
            add("主送机关", "✔", a, "格式正常", "")
        if typ == "请示" and re.search(r"[、，,]", a[:-1]):
            add("主送机关", "✘", a, "请示主送了多个机关", "请示一文一事、只主送一个机关；其余机关放抄送")
        if "各位" in a or "大家" in a:
            add("主送机关", "⚠", a, "称谓不规范", "写具体机关名称，不用「各位」「大家」")

    # 正文
    if not p.body:
        add("正文", "✘", "没有正文", "只有标题和落款", "补上正文；正文每段首行缩进 2 字")
    else:
        counts = {k: sum(1 for x, _ in p.body if x == k) for k in ("h1", "h2", "h3", "h3bad")}
        add("正文", "✔",
            f"{len(p.body)} 段（一级 {counts['h1']}、二级 {counts['h2']}、三级 {counts['h3']}）",
            "段落结构已认出", "")

        text = p.body_text()
        hits = []
        for s in sentences(text):
            for w in COLLOQUIAL:
                if w in s:
                    i = s.find(w)
                    hits.append((w, s[max(0, i - 10):i + len(w) + 10]))
        if hits:
            seen = {}
            for w, ctx in hits:
                seen.setdefault(w, []).append(ctx)
            cur = "、".join(f"「{w}」{len(v)} 处" for w, v in seen.items())
            sample = hits[0][1]
            add("正文用语", "✘", cur, f"用了口语：…{sample}…",
                "口语、方言改成书面语（我们→本局/我单位，搞好→做好/组织好）；引用领导讲话原文除外")
        else:
            add("正文用语", "✔", "没发现口语", "符合", "")

        # 层次序号
        seq_issues = []
        h1_seen = 0
        h2_here = False
        nums = []
        for kind, s in p.body:
            if kind == "h1":
                h1_seen += 1
                h2_here = False
                nums.append(cn2int(H1_RE.match(s).group(1)))
                if not H1_RE.match(s).group(2).strip():
                    seq_issues.append(f"「{s.strip()}」后面没有标题文字")
            elif kind == "h2":
                if h1_seen == 0:
                    seq_issues.append(f"「{s[:6]}…」前面没有一级标题「一、」，层次跳级")
                h2_here = True
            elif kind == "h3":
                if not h2_here:
                    seq_issues.append(f"「{s[:6]}…」前面没有二级标题「（一）」，层次跳级")
            elif kind == "h3bad":
                seq_issues.append(f"「{s[:8]}…」第三层用了「1、」")
        expect = 1
        for v in nums:
            if v != expect:
                seq_issues.append(f"一级标题序号从「{expect if expect < 11 else '十'}」跳到「{v}」")
                break
            expect += 1
        if seq_issues:
            add("层次序号", "✘", "；".join(seq_issues[:3]) + ("等" if len(seq_issues) > 3 else ""),
                "层次序号不规范", "顺序是一、→（一）→1.，不能跳级；第三层用「1.」不是「1、」；序号后接标题，不加空格")
        else:
            add("层次序号", "✔", "一、→（一）→1. 顺序正确", "符合", "")

        # 结束语
        if ENDINGS.get(typ):
            last = [x for k, x in p.body if k == "body"][-1] if any(k == "body" for k, _ in p.body) else ""
            if not any(w in text[-120:] for w in ENDINGS[typ]):
                add("结束语", "⚠", "正文结尾没有固定结束语", f"{typ}的结尾缺规范用语",
                    END_ADVICE[typ])
            else:
                add("结束语", "✔", "有规范结束语", "符合", "")

        # 空格顶格
        lead = sum(1 for _, s in p.body if s.startswith(("　", " ")))
        if lead:
            add("段落缩进", "⚠", f"{lead} 段用空格顶出了缩进",
                "靠空格排版，换个字体就散了", "删掉行首空格，用段落格式的首行缩进 2 字符，format 会自动处理")

    # 附件说明
    names = p.attach_names
    body_text = p.body_text()
    if not names:
        if "附件" in body_text:
            add("附件说明", "✘", "正文提到附件，但没有附件说明",
                "正文说「见附件」，后面却没列附件", "正文下空一行左空二字写「附件：」，多个附件用 1. 2. 编号")
        else:
            add("附件说明", "✔", "没有附件", "符合", "")
    else:
        cur = "；".join(f"{no + '.' if no else ''}{nm}" for no, nm in names)
        add("附件说明", "✔", f"{len(names)} 件：{cur}", "已认出", "")
        if len(names) == 1 and names[0][0] is not None:
            add("附件说明", "⚠", cur, "只有 1 个附件却编了序号",
                "附件只有 1 个时不编序号，写「附件：名称」")
        if len(names) > 1 and any(no is None for no, _ in names):
            add("附件说明", "✘", cur, "多个附件没有编号", "多个附件用阿拉伯数字编号：1. 2. 3.，序号后加下圆点，名称后不加标点")
        if any(re.search(r"[。，；、]$", nm) for _, nm in names):
            add("附件说明", "⚠", cur, "附件名称后面加了标点", "附件名称后不加标点；回行时与上一行附件名称首字对齐")
        nums = {int(no) for no, _ in names if no}
        mentioned = set()
        for m in re.finditer(r"附件\s*([0-9一二三四五六七八九十]+)", body_text):
            v = m.group(1)
            mentioned.add(int(v) if v.isdigit() else cn2int(v))
        missing = sorted(x for x in mentioned if x not in nums)
        if missing:
            add("附件说明", "✘",
                "正文提到附件" + "、".join(str(x) for x in missing) + "，附件说明里没有",
                "正文和附件说明对不上", "补上缺的附件，或把正文里的附件编号改成实际有的")
        unused = sorted(x for x in nums if x not in mentioned)
        if unused:
            add("附件说明", "·", "附件" + "、".join(str(x) for x in unused) + " 正文没引用",
                "正文没提到这个附件", "确认还要不要；要的话在正文里写「见附件" + str(unused[0]) + "」")

    # 署名与日期
    if typ == "纪要":
        if p.signature or p.date:
            add("落款", "⚠", f"{p.signature or '无署名'}／{p.date or '无日期'}",
                "纪要一般不加发文机关署名和成文日期", "删掉落款，时间写在标题下或版记的印发日期里")
        else:
            add("落款", "✔", "没有（纪要）", "符合", "")
    else:
        if not p.signature:
            add("发文机关署名", "✘", "没有", "缺发文机关署名", "正文（或附件说明）下空一行，右空二字写发文机关全称或规范化简称")
        else:
            add("发文机关署名", "✔", p.signature, "已认出", "")
            org = title_org(p.title)
            if org and not same_org(org, p.signature):
                add("发文机关署名", "✘", f"标题是「{org}」，落款是「{p.signature}」",
                    "落款单位和标题里的发文机关不一致", "统一成一个单位；联合行文要把所有机关都写上")
        if not p.date:
            add("成文日期", "✘", "没有", "缺成文日期", "在署名下一行写日期，右空四字；用阿拉伯数字")
        else:
            info = date_info(p.date)
            if not info:
                add("成文日期", "✘", p.date, "认不出日期", "写成「2025年3月10日」")
            elif not info["valid"]:
                add("成文日期", "✘", p.date, "日期不合法（月或日超出范围）", "核对年月日")
            else:
                canon = canonical_date(info)
                if p.date != canon:
                    add("成文日期", "✘", p.date, f"格式不对，应为 {canon}",
                        "用阿拉伯数字，年标全称，月、日不编虚位（1 不写成 01），不用 2025-03-10 这种写法")
                else:
                    add("成文日期", "✔", p.date, "格式正确", "")

    # 附注
    if typ == "请示" and not p.note:
        add("附注", "⚠", "没有", "请示缺附注（联系人及电话）",
            "成文日期下一行左空二字，加圆括号写「（联系人：××，电话：×××）」")
    elif p.note:
        if not is_note(p.note):
            add("附注", "⚠", p.note, "附注没加圆括号", "附注用圆括号括起来，左空二字排在成文日期下一行")
        else:
            add("附注", "✔", p.note, "已认出", "")
    else:
        add("附注", "✔", "没有", "符合", "")

    # 版记
    if p.record:
        add("版记", "✔", "；".join(p.record), "已认出", "")
        if not any(x.startswith("抄送") for x in p.record):
            add("版记", "·", "版记里没有抄送", "没有抄送机关", "没有抄送可不写；有抄送写「抄送：××，××。」，末尾加句号")
    elif typ == "纪要":
        add("版记", "⚠", "没有", "纪要缺版记", "纪要要有版记：抄送机关、印发机关和印发日期")
    else:
        add("版记", "·", "没有", "正式印发时才有版记", "内部草稿可以没有；正式文件在最后一页加版记")

    # 版式
    if style is None:
        add("版式", "✔", "txt 没有版式信息", "格式会在 format 时统一设置", "")
    else:
        tf = style.get("title_font") or ""
        ts = style.get("title_size")
        if ts is None or abs(ts - SIZE_TITLE) > 0.6 or "小标宋" not in tf:
            add("标题版式", "⚠", f"{tf or '默认字体'}，{ts or '默认字号'}" + (" pt" if ts else ""), "标题不是 2 号小标宋",
                "标题用 2 号方正小标宋简体，居中；format 会自动改")
        else:
            add("标题版式", "✔", f"{tf}，{ts} pt", "符合", "")
        font = style.get("font") or ""
        if "仿宋" not in font:
            add("正文字体", "⚠", font or "默认字体", "不是仿宋",
                "正文用 3 号仿宋_GB2312；format 会自动改（本机没装这个字体时 Word 会替代显示，打印前换装好字体的电脑）")
        else:
            add("正文字体", "✔", font, "符合", "")
        size = style.get("size")
        if size is None or abs(size - SIZE_BODY) > 0.6:
            add("正文字号", "⚠", f"{size} pt" if size else "默认字号", "不是三号（16 pt）", "正文用三号字；format 会自动改")
        else:
            add("正文字号", "✔", "三号（16 pt）", "符合", "")
        line = style.get("line")
        if line is None or abs(line - LINE_BODY) > 0.6:
            add("行距", "⚠", f"{line or '单倍/未设置'} pt" if line else "未设置固定行距",
                "不是固定值 28 磅", "正文行距设固定值 28 磅；format 会自动改")
        else:
            add("行距", "✔", "固定 28 磅", "符合", "")
        indent = style.get("indent")
        if not indent or indent < 20:
            add("首行缩进", "⚠", f"{indent or 0} pt", "正文没有首行缩进 2 字",
                "正文每段首行缩进 2 字符（三号字约 32 磅）；format 会自动改")
        else:
            add("首行缩进", "✔", f"{indent} pt", "符合", "")
        m = style.get("margins")
        want = (3.7, 3.5, 2.8, 2.6)
        if m and all(abs(a - b) <= 0.06 for a, b in zip(m, want)):
            add("页边距", "✔", f"上{m[0]} 下{m[1]} 左{m[2]} 右{m[3]} 厘米", "符合", "")
        else:
            cur = f"上{m[0]} 下{m[1]} 左{m[2]} 右{m[3]} 厘米" if m else "没读到"
            add("页边距", "⚠", cur, "不是公文标准页边距",
                "上 3.7、下 3.5、左 2.8、右 2.6 厘米（A4）；format 会自动改")
        add("页码", "✔" if style.get("page") else "⚠",
            "有" if style.get("page") else "没有",
            "" if style.get("page") else "没有页码",
            "页码用 4 号宋体阿拉伯数字，数字左右各放一条一字线（— 1 —），单页居右、双页居左；format 会自动加")

    add("版头", "·", "文档里没有份号、密级、紧急程度、发文机关标志、发文字号",
        "本技能不生成红头版头",
        "需要红头文件（套红、发文字号、签发人）时，用单位模板在 Word 里套；本技能只排标题以下的正文部分")
    return rows


def print_report(p: Parsed, typ: str, rows: list):
    counts = {k: sum(1 for x, _ in p.body if x == k) for k in ("h1", "h2", "h3", "h3bad")}
    parts = []
    if p.addressee:
        parts.append("主送机关")
    if p.body:
        parts.append(f"正文 {len(p.body)} 段（一级 {counts['h1']}、二级 {counts['h2']}、"
                     f"三级 {counts['h3']}）")
    if p.attach_names:
        parts.append(f"附件说明 {len(p.attach_names)} 件")
    if p.signature:
        parts.append("发文机关署名")
    if p.date:
        parts.append("成文日期")
    if p.note:
        parts.append("附注")
    if p.record:
        parts.append("版记")
    print(f"公文格式检查：{p.name}")
    print(f"文种：{typ}")
    print("读到：" + "、".join(parts) + "\n")
    for el, cur, issue, advice, lv in rows:
        print(f"{lv} {el}｜{cur}")
        if issue and lv != "✔":
            print(f"   问题：{issue}")
        if advice and lv != "✔":
            print(f"   建议：{advice}")
    n_bad = sum(1 for r in rows if r[4] == "✘")
    n_warn = sum(1 for r in rows if r[4] == "⚠")
    n_info = sum(1 for r in rows if r[4] == "·")
    print(f"\n共 {len(rows)} 条：✘ {n_bad} 条必须改、⚠ {n_warn} 条建议改、· {n_info} 条提示。")


# ---------------------------------------------------------------- 检查表

def write_xlsx(rows: list, path: Path, heading: str):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    ws = wb.active
    ws.title = "格式检查"
    ws["A1"] = heading
    ws["A1"].font = Font(bold=True, size=12)
    ws.merge_cells("A1:F1")
    head = ["序号", "要素", "现状", "问题", "建议", "级别"]
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
    for i, (el, cur, issue, advice, lv) in enumerate(rows, 3):
        for j, v in enumerate((i - 2, el, cur, issue or "—", advice or "—", lv), 1):
            c = ws.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=True,
                                    horizontal="center" if j in (1, 6) else "left")
            c.border = border
            if lv == "✘":
                c.fill = PatternFill("solid", fgColor="FCE4E4")
            elif lv == "⚠":
                c.fill = PatternFill("solid", fgColor="FFF2CC")
    for j, w in enumerate([6, 14, 44, 42, 52, 6], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    ws.row_dimensions[1].height = 22
    wb.save(str(path))
    return path


# ---------------------------------------------------------------- 排版

def _set_font(run, east: str, size: float, bold: bool = False):
    from docx.oxml.ns import qn
    from docx.shared import Pt
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = FONT_LATIN
    rPr = run._element.get_or_add_rPr()
    rf = rPr.find(qn("w:rFonts"))
    if rf is None:
        from docx.oxml import OxmlElement
        rf = OxmlElement("w:rFonts")
        rPr.insert(0, rf)
    rf.set(qn("w:ascii"), FONT_LATIN)
    rf.set(qn("w:hAnsi"), FONT_LATIN)
    rf.set(qn("w:cs"), FONT_LATIN)
    rf.set(qn("w:eastAsia"), east)


def _para(d, text="", east=FONT_BODY, size=SIZE_BODY, bold=False, align="justify",
          first_chars=0, left_chars=0, right_chars=0, line_pt=LINE_BODY, keep_next=False):
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.oxml.ns import qn
    from docx.shared import Pt
    al = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
          "right": WD_ALIGN_PARAGRAPH.RIGHT, "justify": WD_ALIGN_PARAGRAPH.JUSTIFY}[align]
    p = d.add_paragraph()
    p.alignment = al
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = Pt(line_pt)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.keep_with_next = keep_next
    if first_chars:
        pf.first_line_indent = Pt(first_chars * size)
    if left_chars:
        pf.left_indent = Pt(left_chars * size)
    if right_chars:
        pf.right_indent = Pt(right_chars * size)
    ind = p._p.get_or_add_pPr().find(qn("w:ind"))
    if ind is not None:
        if first_chars:
            ind.set(qn("w:firstLineChars"), str(int(first_chars * 100)))
        if left_chars:
            ind.set(qn("w:leftChars"), str(int(left_chars * 100)))
        if right_chars:
            ind.set(qn("w:rightChars"), str(int(right_chars * 100)))
    if text:
        run = p.add_run(text)
        _set_font(run, east, size, bold)
    return p


def _border(p, edges):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    pPr = p._p.get_or_add_pPr()
    bdr = pPr.find(qn("w:pBdr"))
    if bdr is None:
        bdr = OxmlElement("w:pBdr")
        pPr.insert_element_before(bdr, "w:shd", "w:tabs", "w:suppressAutoHyphens",
                                  "w:kinsoku", "w:wordWrap", "w:overflowPunct",
                                  "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN",
                                  "w:bidi", "w:adjustRightInd", "w:snapToGrid",
                                  "w:spacing", "w:ind", "w:contextualSpacing",
                                  "w:mirrorIndents", "w:suppressOverlap", "w:jc",
                                  "w:textDirection", "w:textAlignment",
                                  "w:textboxTightWrap", "w:outlineLvl", "w:divId",
                                  "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange")
    for edge in edges:
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "8")
        el.set(qn("w:space"), "1")
        el.set(qn("w:color"), "000000")
        bdr.append(el)


def _field_runs(p, size=SIZE_PAGE, east=FONT_NUM):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    def add_el(tag, **kw):
        r = p.add_run()
        _set_font(r, east, size)
        el = OxmlElement(tag)
        for k, v in kw.items():
            el.set(qn("w:" + k), v)
        r._element.append(el)

    add_el("w:fldChar", fldCharType="begin")
    r = p.add_run()
    _set_font(r, east, size)
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = " PAGE "
    r._element.append(it)
    add_el("w:fldChar", fldCharType="separate")
    r = p.add_run("1")
    _set_font(r, east, size)
    add_el("w:fldChar", fldCharType="end")


def _page_numbers(d):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt
    d.settings.odd_and_even_pages_header_footer = True
    sec = d.sections[0]
    for footer, side in ((sec.footer, "right"), (sec.even_page_footer, "left")):
        p = footer.paragraphs[0]
        for r in list(p.runs):
            r._element.getparent().remove(r._element)
        p.alignment = (WD_ALIGN_PARAGRAPH.RIGHT if side == "right"
                       else WD_ALIGN_PARAGRAPH.LEFT)
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        if side == "right":
            pf.right_indent = Pt(SIZE_PAGE)
        else:
            pf.left_indent = Pt(SIZE_PAGE)
        _set_font(p.add_run("— "), FONT_NUM, SIZE_PAGE)
        _field_runs(p)
        _set_font(p.add_run(" —"), FONT_NUM, SIZE_PAGE)


def build(p: Parsed, typ: str, out: Path):
    from docx import Document
    from docx.shared import Cm, Pt
    from docx.oxml.ns import qn

    d = Document()
    st = d.styles["Normal"]
    st.font.name = FONT_BODY
    st.font.size = Pt(SIZE_BODY)
    rPr = st.element.get_or_add_rPr()
    rf = rPr.find(qn("w:rFonts"))
    if rf is None:
        from docx.oxml import OxmlElement
        rf = OxmlElement("w:rFonts")
        rPr.insert(0, rf)
    rf.set(qn("w:eastAsia"), FONT_BODY)
    rf.set(qn("w:ascii"), FONT_LATIN)
    rf.set(qn("w:hAnsi"), FONT_LATIN)

    sec = d.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(3.7)
    sec.bottom_margin = Cm(3.5)
    sec.left_margin = Cm(2.8)
    sec.right_margin = Cm(2.6)
    sec.header_distance = Cm(1.5)
    sec.footer_distance = Cm(2.5)

    changes = []
    if p.ws_count:
        changes.append(f"去掉行首空格 {p.ws_count} 处，改用首行缩进 2 字")
    title = re.sub(r"\s+", " ", p.title).strip()
    _para(d, title, FONT_TITLE, SIZE_TITLE, align="center", line_pt=LINE_TITLE)
    if p.addressee:
        addr = p.addressee.rstrip()
        if not addr.endswith(("：", ":")):
            addr += "："
            changes.append("主送机关结尾补全角冒号")
        elif addr.endswith(":"):
            addr = addr[:-1] + "："
            changes.append("主送机关的半角冒号改全角")
        _para(d, "")
        _para(d, addr, FONT_BODY, SIZE_BODY, align="left", line_pt=LINE_BODY)
    else:
        _para(d, "")

    for kind, text in p.body:
        text = re.sub(r"\s+", " ", text) if kind in ("h1", "h2", "h3", "h3bad") else text
        if kind in ("h1", "h2"):
            _para(d, text, FONT_H1 if kind == "h1" else FONT_H2, SIZE_BODY,
                  first_chars=2, keep_next=True)
        elif kind == "h3":
            _para(d, text, FONT_BODY, SIZE_BODY, bold=True, first_chars=2, keep_next=True)
        elif kind == "h3bad":
            fixed = H3BAD_RE.sub(lambda m: f"{m.group(1)}.{m.group(2)}", text)
            changes.append(f"三级序号「{text[:6]}…」改成「1.」")
            _para(d, fixed, FONT_BODY, SIZE_BODY, bold=True, first_chars=2, keep_next=True)
        else:
            _para(d, text, FONT_BODY, SIZE_BODY, first_chars=2)

    if p.attach_names:
        _para(d, "")
        for i, (no, nm) in enumerate(p.attach_names):
            if i == 0:
                _para(d, "附件：" + (f"{no}." if no else "") + nm,
                      FONT_BODY, SIZE_BODY, first_chars=2)
            else:
                _para(d, (f"{no}." if no else "") + nm,
                      FONT_BODY, SIZE_BODY, left_chars=5)

    if p.signature:
        _para(d, "")
        _para(d, p.signature, FONT_BODY, SIZE_BODY, align="right", right_chars=4)
    if p.date:
        info = date_info(p.date)
        text = canonical_date(info) if info and info.get("valid") else p.date
        if text != p.date:
            changes.append(f"成文日期「{p.date}」改成「{text}」")
        _para(d, text, FONT_BODY, SIZE_BODY, align="right", right_chars=4)
    if p.note:
        note = p.note if is_note(p.note) else f"（{p.note.lstrip('附注：:')}）"
        _para(d, note, FONT_BODY, SIZE_BODY, first_chars=2)

    if p.record:
        _para(d, "")
        for i, line in enumerate(p.record):
            para = _para(d, normalize(line), FONT_BODY, SIZE_RECORD, align="left",
                         line_pt=24)
            _border(para, ["top"] if i == 0 else ["bottom"])

    _page_numbers(d)
    d.save(str(out))
    return out, changes


# ---------------------------------------------------------------- 命令

def cmd_sample(a):
    from docx import Document
    d = Document()
    for line in SAMPLE:
        d.add_paragraph(line)
    out = hk.new_path(Path.cwd() / "公文草稿.docx")
    d.save(str(out))
    print(f"已存：{out}")
    print("这是一份没排过版的草稿，故意留了 3 处问题，用来试 check / format：")
    print("  1. 成文日期写成「2025年03月10日」，月份编了虚位")
    print("  2. 正文有口语：「搞好报名组织」「我们将在……」")
    print("  3. 正文说「见附件3」，附件说明里只有 1、2 两件")
    print("\n接着跑：check 公文草稿.docx　和　format 公文草稿.docx --type 通知")
    return 0


def cmd_check(a):
    path = hk.need_file(a.file, ".docx", ".txt")
    if a.type and a.type not in TYPES:
        raise hk.UserError(f"不认识的文种「{a.type}」，只能是：{'、'.join(TYPES)}")
    p, style, ntables = load_file(path)
    typ = a.type or infer_type(p.title)
    rows = check(p, typ, style)
    print_report(p, typ, rows)
    if ntables:
        print(f"\n注：文中有 {ntables} 个表格，表格内容没读，表格另附或手工检查。")
    out = write_xlsx(rows, hk.new_path(Path.cwd() / "公文格式检查表.xlsx"),
                     f"{path.name} 公文格式检查（{typ}）")
    print(f"已存检查表：{out}")
    return 0


def cmd_format(a):
    path = hk.need_file(a.file, ".docx", ".txt")
    if a.type and a.type not in TYPES:
        raise hk.UserError(f"不认识的文种「{a.type}」，只能是：{'、'.join(TYPES)}")
    p, style, ntables = load_file(path)
    typ = a.type or infer_type(p.title)
    if a.type and a.type not in p.title:
        print(f"注意：按「{typ}」排，但标题里没有「{typ}」二字。\n")
    rows = check(p, typ, style)
    out, changes = build(p, typ, hk.new_path(Path.cwd() / "规范公文.docx"))
    xls = write_xlsx(rows, hk.new_path(Path.cwd() / "公文格式检查表.xlsx"),
                     f"{path.name} 排版前检查（按{typ}排版）")

    print(f"按「{typ}」排版：{path.name}")
    print(f"已存：{out}")
    print(f"检查表：{xls}")
    print("\n改的格式：" + (f"{len(changes)} 处" if changes else "没有，原稿格式就对"))
    for c in changes:
        print(f"  · {c}")
    if not changes:
        print("  · 文字一个字没改，只重排了版式")
    print("\n版式：A4；页边距 上 3.7 / 下 3.5 / 左 2.8 / 右 2.6 厘米")
    print("  标题：2 号方正小标宋，居中；主送机关：3 号仿宋，居左顶格")
    print("  正文：3 号仿宋_GB2312，固定行距 28 磅，首行缩进 2 字")
    print("  一级标题「一、」黑体；二级「（一）」楷体；三级「1.」仿宋加粗")
    print("  成文日期右空四字；页码 4 号宋体「— 1 —」，单页右下、双页左下")
    print("\n没做的（要在 Word 里手工处理）：")
    print("  · 红头（发文机关标志）、份号、密级、紧急程度、发文字号、签发人")
    print("  · 印章位置、版记的分隔线位置（版记文字已按 4 号仿宋排好）")
    print("  · 本机没装方正小标宋简体、仿宋_GB2312 时，Word 会用替代字体显示，打印前在装好字体的电脑上看一遍")
    if ntables:
        print(f"  · 文中有 {ntables} 个表格，没排版，打开后手工调")
    if "✘" in [r[4] for r in rows]:
        n = sum(1 for r in rows if r[4] == "✘")
        print(f"\n还有 {n} 条 ✘ 是内容问题（口语、缺要素、附件对不上），格式修不了，看检查表逐条改。")
    return 0


def doctor():
    print(f"Python {platform.python_version()}（{platform.system()} {platform.machine()}）")
    ok = True
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能读 .docx、能写规范公文")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能写格式检查表")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("只认 .docx 和 .txt；.doc 先用 Word 另存为 .docx。")
    print("这个技能在本机运行：不联网、不用 Key、不上传文件、不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


SAMPLE = [
    "XX市应急管理局关于开展2025年度安全生产培训工作的通知",
    "各区县应急管理局，局属各单位：",
    "为提升全市应急管理系统安全生产监管能力，根据年度工作安排，现将2025年度安全生产培训有关事项通知如下：",
    "一、培训对象",
    "（一）各区县应急管理局",
    "1.分管安全生产工作的负责人。",
    "2.安全监管业务骨干。",
    "（二）局属各单位",
    "1.安全生产管理人员。",
    "二、培训内容",
    "（一）政策法规",
    "1.《中华人民共和国安全生产法》重点条款解读。",
    "2.生产安全事故报告和调查处理规定。",
    "（二）实务操作",
    "1.重点行业领域隐患排查方法。",
    "2.应急处置预案编制与演练组织。",
    "三、培训安排",
    "培训分两期举办，每期3天，具体课程安排见附件3。",
    "四、工作要求",
    "（一）各单位要高度重视，搞好报名组织工作。",
    "（二）我们将在培训结束后统一组织考核，考核结果纳入年度安全生产考核。",
    "请于2025年3月20日前将报名表报送市局培训处。",
    "特此通知。",
    "附件：1.2025年度安全生产培训计划",
    "2.参训人员报名表",
    "XX市应急管理局",
    "2025年03月10日",
]


def main(argv=None):
    p = argparse.ArgumentParser(prog="gw.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    s.add_parser("sample", help="在当前目录造一份公文草稿 公文草稿.docx（故意留 3 处问题）")
    c = s.add_parser("check", help="检查公文格式：标题、主送、正文、附件、落款、日期、版式")
    c.add_argument("file")
    c.add_argument("--type", help="文种：通知 / 请示 / 报告 / 函 / 纪要（不写就按标题判断）")
    c = s.add_parser("format", help="按 GB/T 9704-2012 排版，出 规范公文.docx 和检查表")
    c.add_argument("file")
    c.add_argument("--type", help="文种：通知 / 请示 / 报告 / 函 / 纪要（不写就按标题判断）")
    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "format": cmd_format}, argv)


if __name__ == "__main__":
    sys.exit(main())
