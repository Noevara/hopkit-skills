"""专利案例拆解：把权利要求拆成技术特征，对被控产品的做法逐一比对（相同/等同/不同/缺失），
按全面覆盖原则给结论，出特征对照表和案例报告。用于教学、无效分析和侵权预警的初步材料，
不是法律意见。全部本机运行，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
from pathlib import Path

import hk_route as hk

# 打包后 hk_route.py 就在 scripts/ 里，hk.ROOT 就是技能目录；开发时它在 ../_common，
# hk.ROOT 会指到上一级，这里纠回来（只影响本进程），find/list 才能读到本技能的 routes.json。
if not (hk.ROOT / "references" / "routes.json").exists():
    hk.ROOT = Path(__file__).resolve().parent.parent

DISCLAIM = ("本报告是按用户提供的材料做的初步技术比对，不构成法律意见，也不能替代专利代理师、"
            "律师出具的专业意见；结论以生效裁判、复审无效决定或行政处理决定为准。")

DEC = {"S": "相同", "E": "等同", "D": "不同", "M": "缺失"}
DEC_FULL = {"S": "相同（S）", "E": "等同（E）", "D": "不同（D）", "M": "缺失（M）"}

# 判定阈值：机器初判只给起点，用户要在 Excel 里改
S_TH = 0.60   # 相似度到这个数，初判相同
E_TH = 0.28   # 到这个数，初判等同
WEAK = 0.10   # 低于这个数，认定被控产品没有对应做法

SPLIT_MODES = ("auto", "semi", "dun", "line", "num")
SPLIT_NAME = {"auto": "分号/顿号/编号", "semi": "分号", "dun": "顿号", "line": "按行", "num": "编号"}
OPT_WORDS = ("优选", "可选", "例如", "最好", "进一步", "尤其", "比如", "譬如")


# ---------- 文字处理 ----------

def norm(s):
    """只把全角数字和字母转成半角、收掉多余空白；中文标点原样保留（NFKC 会把「，」变成「,」）。"""
    s = str(s) if s is not None else ""
    out = []
    for c in s:
        o = ord(c)
        if 0xFF10 <= o <= 0xFF19 or 0xFF21 <= o <= 0xFF3A or 0xFF41 <= o <= 0xFF5A:
            out.append(chr(o - 0xFEE0))
        elif c in ("　", "\xa0"):
            out.append(" ")
        else:
            out.append(c)
    return re.sub(r"[ \t]+", " ", "".join(out)).strip()


# 编号式分隔：S1、 1) （1） ① a.
NUM_MARK = re.compile(
    r"(?:^|(?<=[；;。：:\n]))\s*(?:S\d{1,2}|[（(][0-9一二三四五六七八九十]{1,2}[)）]"
    r"|[0-9]{1,2}\s*[)）.．、]|[①②③④⑤⑥⑦⑧⑨⑩]|[a-zA-Z]\s*[)）.．、])"
)
SEMI = re.compile(r"[；;]")
LINE = re.compile(r"\n+")
DUN = re.compile(r"、")
LEAD_MARK = re.compile(
    r"^\s*(?:[（(][0-9一二三四五六七八九十]{1,2}[)）]|[0-9]{1,2}\s*[)）.．、]"
    r"|[①②③④⑤⑥⑦⑧⑨⑩]|[a-zA-Z]\s*[)）.．、]|S\d{1,2}\s*[、.．]?"
    r"|[一二三四五六七八九十]{1,2}\s*[、.．)）])\s*"
)
TAIL_PUNCT = "。；;，,、：: ）)】」”\"'"


def _clean_piece(s):
    s = norm(s)
    s = LEAD_MARK.sub("", s)
    s = s.strip()
    s = s.rstrip(TAIL_PUNCT)
    s = s.lstrip("，,；;、。：: ")
    return s.strip()


def split_claim(text, mode="auto"):
    """把一条权利要求拆成技术特征。

    auto：先按编号（S1、①、（1））或分号/句号拆；再把「甲、乙、丙、丁」这种三个以上的顿号枚举拆开。
    semi：只按分号拆。dun：只按顿号拆。line：按行拆。num：只按编号拆。
    """
    t = norm(text)
    if not t:
        return []
    if mode == "line":
        parts = LINE.split(t)
    elif mode == "semi":
        parts = SEMI.split(t)
    elif mode == "dun":
        parts = DUN.split(t)
    elif mode == "num":
        parts = NUM_MARK.split(t)
    else:  # auto
        if NUM_MARK.search(t):
            parts = NUM_MARK.split(t)
        else:
            parts = SEMI.split(t)
        if len(parts) == 1 and "。" in t:
            parts = t.split("。")
    out = []
    for p in parts:
        p = _clean_piece(p)
        if not p:
            continue
        if mode == "auto":
            items = [_clean_piece(x) for x in DUN.split(p)]
            items = [x for x in items if x]
            if len(items) >= 3 and all(len(x) >= 3 for x in items):
                out.extend(items)
                continue
        out.append(p)
    seen, uniq = set(), []
    for p in out:
        if p not in seen:
            seen.add(p)
            uniq.append(p)
    return uniq


def need_of(text):
    """必要技术特征还是可选：以「优选、可选、例如」开头的算可选。"""
    head = norm(text)[:6]
    return "可选" if any(head.startswith(w) for w in OPT_WORDS) else "必要技术特征"


def int_of(v):
    s = norm(v)
    m = re.search(r"\d+", s)
    return int(m.group()) if m else None


# ---------- 读表 ----------

HEAD_NO = ("编号", "序号", "项号")
HEAD_TYPE = ("类型", "独/从", "独立/从属")
HEAD_TEXT = ("条文", "权利要求内容", "权利要求书", "权利要求文本", "内容", "文本")
HEAD_FEAT = ("被控产品", "对应做法", "产品做法", "对应特征", "产品特征", "做法")


def _hkey(c):
    return norm(c).replace(" ", "")


def scan_header(rows):
    """在前 12 行里找表头，返回 (行号, {no/type/text: 列号})。"""
    for i, row in enumerate(rows[:12]):
        mp = {}
        for j, c in enumerate(row):
            k = _hkey(c)
            if not k:
                continue
            if k in HEAD_NO or "编号" in k or ("号" == k[-1:] and "权利要求" in k):
                mp.setdefault("no", j)
            if any(t in k for t in HEAD_TYPE) or ("独立" in k and "从属" in k):
                mp.setdefault("type", j)
            if any(t in k for t in HEAD_FEAT) or any(t in k for t in HEAD_TEXT):
                mp.setdefault("text", j)
        if "text" in mp and ("no" in mp or "type" in mp):
            return i, mp
    return None, {}


def read_book(f):
    """读成二维表，返回行列表。.xlsx / .xlsm / .csv。"""
    suffix = f.suffix.lower()
    if suffix == ".csv":
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)]
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 另存为 .xlsx，或者另存为 .csv 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception:  # noqa: BLE001
        raise hk.UserError(f"这个表打不开（{f.name}）：确认没加密、不是改了后缀的 .xls")
    try:
        for name in wb.sheetnames:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                return rows
        return []
    finally:
        wb.close()


def looks_like(f):
    """判断这张表是权利要求表还是产品特征表。"""
    try:
        rows = read_book(f)
    except hk.UserError:
        return None
    _, mp = scan_header(rows)
    if not mp:
        return None
    hi = scan_header(rows)[0]
    hdr = [_hkey(c) for c in rows[hi]]
    feat_hit = any(any(t in c for t in HEAD_FEAT) for c in hdr if c)
    type_hit = any(any(t in c for t in HEAD_TYPE) for c in hdr if c)
    if feat_hit and not type_hit:
        return "features"
    return "claims"


def read_claims(f):
    rows = read_book(f)
    hi, mp = scan_header(rows)
    if hi is None:
        raise hk.UserError(f"{f.name} 里没认出表头：至少要有一列写「条文」（权利要求的内容），"
                           f"可以再加「权利要求号」「类型（独立/从属）」")
    has_type = "type" in mp
    out = []
    for ri, row in enumerate(rows[hi + 1:], hi + 2):
        cell = lambda k: (norm(row[mp[k]]) if k in mp and mp[k] < len(row) else "")
        text = cell("text")
        if not text and not any(norm(c) for c in row):
            continue
        raw_no, raw_type = cell("no"), cell("type")
        kind = kind_of(raw_type, text)
        out.append({"row": ri, "no": int_of(raw_no), "no_raw": raw_no,
                    "type_raw": raw_type, "kind": kind, "text": text,
                    "has_type_col": has_type})
    return out


def kind_of(raw, text=""):
    """认类型：先看填的值，没填就按条文里有没有引用别的权利要求来推断。"""
    s = norm(raw)
    if "独立" in s or s.startswith("独"):
        return "独立"
    if s:
        if "从属" in s or s.startswith("从") or "附加" in s:
            return "从属"
        return None
    t = norm(text)
    if not t:
        return None
    return "从属" if REF_ANY.search(t) else "独立"


def read_features(f):
    rows = read_book(f)
    hi, mp = scan_header(rows)
    if hi is None:
        raise hk.UserError(f"{f.name} 里没认出表头：要有一列写「被控产品对应做法」，"
                           f"可以再加「特征编号」")
    out = []
    for ri, row in enumerate(rows[hi + 1:], hi + 2):
        cell = lambda k: (norm(row[mp[k]]) if k in mp and mp[k] < len(row) else "")
        text = cell("text")
        if not text:
            continue
        out.append({"row": ri, "no": cell("no"), "text": text})
    return out


# ---------- 特征分解 ----------

REF = re.compile(r"权利要求\s*([0-9]+(?:\s*(?:至|到|~|-|－|和|及|或|、|,|，)\s*[0-9]+)*)")
REF_ANY = re.compile(r"权利要求\s*[0-9一二三四五六七八九十]|前述(?:任一项)?权利要求")


def refs_of(text):
    """一条从属权利要求引用了哪几项。"""
    got = []
    for m in REF.finditer(norm(text)):
        g = m.group(1)
        nums = [int(x) for x in re.findall(r"\d+", g)]
        if len(nums) >= 2 and re.search(r"[至到~\-－]", g):
            nums = list(range(min(nums), max(nums) + 1))
        for n in nums:
            if n not in got:
                got.append(n)
    return got


def fill_numbers(claims):
    """没编号的按行位置补上，返回补了哪几行。"""
    used = {c["no"] for c in claims if c["no"]}
    fixed = []
    for i, c in enumerate(claims):
        if c["no"] is None:
            n = i + 1
            while n in used:
                n += 1
            c["no"] = n
            used.add(n)
            fixed.append((c["row"], n))
    return fixed


def decompose(claims, mode="auto"):
    """每条权利要求拆成技术特征，编号 A1、A2…（第 1 项用 A，第 2 项用 B，依此类推）。"""
    feats = []
    for idx, c in enumerate(claims):
        letter = chr(ord("A") + idx) if idx < 26 else "C%d" % (idx + 1)
        for k, p in enumerate(split_claim(c["text"], mode), 1):
            feats.append({"label": f"{letter}{k}", "ci": idx, "claim": c["no"],
                          "kind": c["kind"], "text": p, "need": need_of(p),
                          "scope": False, "dec": None, "why": "", "prod": "", "by": "机器初判"})
    return feats


def _parents(claims, idx, warns, seen=None):
    """从属权利要求往上找它引用的权项（多项从属只走第一条引用）。"""
    seen = seen or set()
    c = claims[idx]
    if c["kind"] != "从属" or idx in seen:
        return set()
    seen.add(idx)
    refs = refs_of(c["text"])
    if not refs:
        warns.append(f"第 {c['no']} 项是从属权利要求，但条文里没写「根据权利要求 X」，"
                     f"没法带出它引用的独权，本次只比这一项自己的附加技术特征")
        return set()
    if len(refs) > 1:
        warns.append(f"第 {c['no']} 项引用了 {'、'.join(map(str, refs))}（多项从属，择一即可），"
                     f"本次按权利要求 {refs[0]} 这一支比对；要按别的分支比，用 --claim 指定那一项")
        refs = refs[:1]
    j = next((i for i, x in enumerate(claims) if x["no"] == refs[0]), None)
    if j is None:
        warns.append(f"第 {c['no']} 项引用了权利要求 {refs[0]}，但表里没有这一项，这条引用先忽略")
        return set()
    return {j} | _parents(claims, j, warns, seen)


def select_claim(claims, want=None):
    """返回 (选中的权项, 参与比对的权项序号集合, 提醒列表)。"""
    warns = []
    if want is not None:
        hit = next((c for c in claims if c["no"] == want), None)
        if hit is None:
            have = "、".join(str(c["no"]) for c in claims)
            raise hk.UserError(f"表里没有第 {want} 项权利要求（现有：{have}）")
    else:
        hit = next((c for c in claims if c["kind"] == "独立"), None)
        if hit is None:
            raise hk.UserError("表里没有独立权利要求，没法按全面覆盖原则比对。"
                               "先补一项独立权利要求，或者用 --claim N 指定要比对的权项。")
    idx = claims.index(hit)
    chain = {idx} | _parents(claims, idx, warns)
    return hit, chain, warns


# ---------- 判定 ----------

STOP = ("其特征在于", "所述的", "所述", "本实用新型", "本发明", "一种", "包括", "包含",
        "设置有", "设有", "设置", "安装在", "安装", "连接在", "连接", "用于", "以及",
        "并且", "其中", "通过", "进行", "可以", "能够", "具有", "和", "与", "及", "的",
        "为", "是", "有", "在", "上", "下", "中")
UNIT = (("毫米", "mm"), ("厘米", "cm"), ("微米", "um"), ("千克", "kg"), ("公斤", "kg"),
        ("分钟", "min"), ("小时", "h"), ("秒", "s"), ("度", "c"))


def _norm_text(s):
    s = norm(s).lower().replace("～", "-").replace("~", "-").replace("－", "-")
    for a, b in UNIT:
        s = s.replace(a, b)
    for w in STOP:
        s = s.replace(w, "")
    return re.sub(r"[^0-9a-z%一-鿿]", "", s)


def _grams(s):
    s = _norm_text(s)
    if len(s) < 2:
        return {s} if s else set()
    return {s[i:i + 2] for i in range(len(s) - 1)}


def sim(a, b):
    """两段技术特征的字面接近程度：2 字组合的重合度，长短悬殊时看包含度。"""
    A, B = _grams(a), _grams(b)
    if not A or not B:
        return 0.0
    inter = len(A & B)
    jac = inter / len(A | B)
    cont = inter / min(len(A), len(B))
    return max(jac, 0.95 * cont)


def judge(feats, product):
    """给每个参与比对的特征打 S/E/D/M，返回 (判定后的特征, 说明)。"""
    rows = [f for f in feats if f["scope"]]
    if not rows or not product:
        return rows
    pairs = []
    for i, f in enumerate(rows):
        for j, p in enumerate(product):
            pairs.append((sim(f["text"], p["text"]), i, j))
    pairs.sort(key=lambda x: (-x[0], x[1], x[2]))
    used_f, used_p = {}, set()
    for sc, i, j in pairs:
        if i in used_f or j in used_p:
            continue
        used_f[i] = (j, sc)
        used_p.add(j)
    for i, f in enumerate(rows):
        if i in used_f:
            j, sc = used_f[i]
            f["prod"] = product[j]["text"]
            if sc >= S_TH:
                f["dec"] = "S"
                f["why"] = f"被控产品做法与特征字面接近（相似度 {sc:.2f}），机器初判相同，请人工确认"
            elif sc >= E_TH:
                f["dec"] = "E"
                f["why"] = (f"字面不同但手段接近（相似度 {sc:.2f}），机器初判等同："
                            f"需按「手段、功能、效果基本相同，本领域普通技术人员无需创造性劳动即可联想到」逐一论证")
            else:
                f["dec"] = "D"
                f["why"] = f"对应做法与特征差异明显（相似度 {sc:.2f}），机器初判不同，请人工复核是否属于改劣设计"
        else:
            free = [k for k in range(len(product)) if k not in used_p]
            sc, k = max(((sim(f["text"], product[k]["text"]), k) for k in free), default=(0.0, -1))
            if sc >= WEAK:
                f["prod"] = product[k]["text"]
                f["dec"] = "D"
                f["why"] = f"被控产品有相近但不相同的做法（相似度 {sc:.2f}），机器初判不同，请人工复核"
            else:
                f["prod"] = ""
                f["dec"] = "M"
                f["why"] = "被控产品材料里没有对应做法，机器初判缺失；没写不等于没有，需要拆机或说明书取证"
    return rows


def parse_dec(v):
    """把判定值认成 S/E/D/M，认不出返回 None。"""
    s = norm(v).upper()
    if not s:
        return None
    for k in ("相同", "等同", "不同", "缺失"):
        if k in s:
            return {"相同": "S", "等同": "E", "不同": "D", "缺失": "M"}[k]
    m = re.search(r"[SEDM]", s)
    if m and len(s) <= 6 and re.fullmatch(r"[SEDM\s（(）)相同等同缺失不]+", s):
        return m.group()
    return None


def apply_decisions(rows, path):
    """把用户在 Excel 里改过的判定读回来。"""
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv")
    book = read_book(f)
    hi, mp = scan_header(book)
    if hi is None:
        raise hk.UserError(f"{f.name} 里没认出表头：要留着「特征编号」和「判定」两列（直接用上一次出的特征对照表改就行）")
    # 判定列不在 scan_header 的默认映射里，单独找
    hdr = [_hkey(c) for c in book[hi]]
    dec_col = next((j for j, c in enumerate(hdr) if c in ("判定", "判定结果", "结论")), None)
    why_col = next((j for j, c in enumerate(hdr) if "理由" in c), None)
    if dec_col is None or "text" not in mp:
        raise hk.UserError(f"{f.name} 里找不到「判定」列：用 compare 出的特征对照表改，别自己新建表")
    got, bad = {}, []
    for ri, row in enumerate(book[hi + 1:], hi + 2):
        label = norm(row[mp["no"]]) if mp.get("no") is not None and mp["no"] < len(row) else ""
        if not label or label in ("特征编号",):
            continue
        v = row[dec_col] if dec_col < len(row) else None
        if v in (None, ""):
            continue
        d = parse_dec(v)
        if d is None:
            bad.append(f"第 {ri} 行「{v}」")
            continue
        why = norm(row[why_col]) if why_col is not None and why_col < len(row) else ""
        got[label] = (d, why)
    if bad:
        raise hk.UserError("判定只认 S / E / D / M（相同 / 等同 / 不同 / 缺失），这几行认不出：" +
                           "、".join(bad))
    n = 0
    for r in rows:
        if r["label"] in got:
            r["dec"], why = got[r["label"]]
            r["why"] = why or ("人工判定：" + DEC[r["dec"]])
            r["by"] = "人工"
            n += 1
    return n


def _counts(n, keys):
    parts = [f"{DEC[k]} {n[k]} 项" for k in keys if n[k]]
    return "、".join(parts) or "0 项"


def verdict(rows):
    """按全面覆盖原则给结论。"""
    need = [r for r in rows if r["need"] == "必要技术特征"]
    pool = need or rows
    n = {k: 0 for k in "SEDM"}
    for r in pool:
        n[r["dec"]] = n.get(r["dec"], 0) + 1
    total = sum(n.values())
    diffs = [r for r in pool if r["dec"] in ("D", "M")]
    if total == 0:
        return {"state": "无法判断", "title": "无法判断",
                "text": "没有可判定的技术特征（权利要求没拆出特征，或产品特征表是空的），先补材料。",
                "n": n, "diffs": diffs}
    if not diffs:
        tip = "等同部分还要逐一论证，不能只凭字面接近下结论。" if n["E"] else ""
        return {"state": "落入", "title": "落入保护范围",
                "text": (f"被控产品的做法覆盖了全部 {total} 项必要技术特征"
                         f"（相同 {n['S']} 项、等同 {n['E']} 项），按全面覆盖原则，落入该权利要求的保护范围。" + tip),
                "n": n, "diffs": diffs}
    if n["S"] + n["E"] == 0:
        head = (f"{total} 项必要技术特征里，{_counts(n, ('D', 'M'))}，"
                f"没有一项能对上，不落入该权利要求的保护范围。")
    else:
        head = (f"{total} 项必要技术特征里只有 {n['S'] + n['E']} 项对得上"
                f"（{_counts(n, ('S', 'E'))}），另有{_counts(n, ('D', 'M'))}。"
                f"全面覆盖原则要求每一项都对上，缺一项即不落入该权利要求的保护范围。")
    return {"state": "不落入", "title": "不落入保护范围", "text": head, "n": n, "diffs": diffs}


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.2)
        sec.left_margin = sec.right_margin = Cm(2.2)

    def run(self, p, text, size=11, font="宋体", bold=False, color=None):
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor
        r = p.add_run("" if text is None else str(text))
        r.font.name = "Times New Roman"
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        r.font.size = Pt(size)
        r.bold = bold
        if color:
            r.font.color.rgb = RGBColor(*color)
        return r

    def p(self, text="", size=11, font="宋体", bold=False, center=False, before=0, after=2, color=None):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.4
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def hint(self, text):
        return self.p(text, 9, color=(120, 120, 120))

    def h(self, text, size=13):
        q = self.p(text, size, "黑体", True, before=10, after=4)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths, size=9):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(r):
                c = t.cell(i, j)
                c.width = Cm(widths[j])
                c.paragraphs[0].text = ""
                self.run(c.paragraphs[0], v, size, "黑体" if hd else "宋体", hd)
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p(after=4)
        return t

    def save(self, out):
        self.d.save(str(out))


def docx_report(out, ctx):
    meta, sel, rows, v = ctx["meta"], ctx["sel"], ctx["rows"], ctx["verdict"]
    d = Doc()
    d.p("专利案例拆解报告", 20, "黑体", True, center=True, after=2)
    d.p(f"{meta.get('title') or '专利侵权比对案例'}　｜　本机生成，不联网、不上传", 9.5,
        color=(110, 110, 110), center=True, after=8)

    d.h("一、案情摘要")
    d.table(["项目", "内容"], [
        ["案件名称", meta.get("title") or "未填"],
        ["专利号", meta.get("patent_no") or "未填"],
        ["专利名称", meta.get("patent_name") or "未填"],
        ["权利人", meta.get("owner") or "未填"],
        ["被控产品", meta.get("product") or "未填"],
        ["被控方", meta.get("accused") or "未填"],
        ["比对基准", f"权利要求 {sel['no']}（{sel['kind']}）"],
        ["材料来源", "；".join(ctx["src"])],
    ], [3.2, 13.0])
    if meta.get("note"):
        d.p("备注：" + meta["note"])
    d.hint("摘要里的信息只来自你填的内容和两张表；没填的写「未填」，不做推测。")

    d.h("二、特征分解")
    cl = ctx["claims"]
    base = f"权利要求 {sel['no']}"
    if len(ctx["chain"]) > 1:
        ref_txt = "、".join(str(cl[i]["no"]) for i in sorted(ctx["chain"]) if cl[i] is not sel)
        base += f"（连同它引用的权利要求 {ref_txt}）"
    d.p(f"按「{SPLIT_NAME.get(ctx['split'], ctx['split'])}」的口径，把{base}拆成 "
        f"{len(ctx['scope'])} 项技术特征参与比对；全表 {len(cl)} 项权利要求共拆出 "
        f"{len(ctx['feats'])} 项特征。", after=4)
    d.table(["特征编号", "来源", "技术特征", "必要性"], [
        [r["label"], f"权利要求 {r['claim']}（{r['kind'] or '类型未填'}）", r["text"], r["need"]]
        for r in ctx["scope"]
    ], [2.0, 3.6, 8.6, 2.0])

    d.h("三、特征对照表")
    d.p("S＝相同，E＝等同，D＝不同，M＝缺失。逐项把权利要求的特征和被控产品的做法放在一起看，"
        "判定理由写在最后一列。", after=4)
    d.table(["编号", "技术特征", "被控产品对应做法", "判定", "理由"], [
        [r["label"], r["text"], r["prod"] or "—", DEC_FULL[r["dec"] or "M"], r["why"]]
        for r in rows
    ], [1.4, 5.2, 4.4, 1.6, 3.8], 8)
    d.hint("表里的判定是机器初判（按字面接近程度），等同、不同的认定必须人工复核后改；"
           "改 Excel 的「判定」列再跑 compare --decisions 可以读回。")

    d.h("四、结论")
    n = v["n"]
    d.p(f"结论：{v['title']}。", 12, "黑体", True, color=(176, 32, 32) if v["state"] == "不落入" else (32, 96, 160))
    d.p(v["text"], after=4)
    d.p(f"统计：相同 {n['S']} 项、等同 {n['E']} 项、不同 {n['D']} 项、缺失 {n['M']} 项"
        f"（共 {sum(n.values())} 项必要技术特征）。")
    if v["diffs"]:
        d.p("差异项（任一成立即不落入）：", bold=True)
        for r in v["diffs"]:
            d.p(f"· {r['label']}（{DEC[r['dec']]}）：{r['text']}", after=2)
    if n["E"]:
        d.p("有等同判定的，必须逐项论证「手段、功能、效果基本相同」和「本领域普通技术人员无需创造性劳动即可联想到」；"
            "禁止反悔、捐献原则、现有技术抗辩也要一并考虑，不能只凭相似度下结论。", 10)

    d.h("五、需要补充的证据")
    d.p("按这次的比对结果，还要补这些材料才够做正式判断：", after=3)
    items = ["权利要求书、说明书及附图（确认权利要求的保护范围，必要时看审查档案里的修改和意见）",
             "专利登记簿副本或年费缴纳记录（确认专利还在有效期内）",
             "被控产品的实物、说明书、销售页面或公证购买记录（固定被控产品到底怎么做）"]
    if any(r["dec"] == "M" for r in rows):
        items.append("缺失项要专门取证：拆机照片或视频、产品说明书、演示视频，证明被控产品是否真的没有这一特征")
    if any(r["dec"] == "E" for r in rows):
        items.append("等同论证材料：教科书、工具书、行业标准、专家意见，说明手段、功能、效果基本相同且容易联想到")
    if any(r["dec"] == "D" for r in rows):
        items.append("不同项要确认是不是改劣设计或规避设计，并回头看其他权利要求有没有覆盖")
    items.append("被控产品的上市时间（先用权、现有技术抗辩）和销售、获利数据（赔偿计算）")
    items.append("现有技术检索报告（为无效宣告或现有技术抗辩做准备）")
    for i, t in enumerate(items, 1):
        d.p(f"{i}. {t}", after=2)

    d.h("六、免责声明")
    d.p("1. 本报告是按你提供的两张表做的技术比对初稿，特征怎么拆、判定怎么下，都要专利代理师或律师复核。", after=2)
    d.p("2. 机器初判只按字面接近程度打分，不理解技术方案；相同、等同、不同的法律认定不由本工具作出。", after=2)
    d.p("3. 本报告用于教学、内部研讨、无效分析和侵权预警的初步材料，不作为起诉、应诉、行政投诉的依据。", after=2)
    d.p(DISCLAIM, 10, color=(120, 120, 120))
    d.save(out)


# ---------- Excel ----------

def write_compare_xlsx(out, ctx):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "特征对照"
    ws["A1"] = f"特征对照表：权利要求 {ctx['sel']['no']} vs 被控产品"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = ("判定 S＝相同、E＝等同、D＝不同、M＝缺失。可以在「判定」「判定理由」两列直接改，"
                "改完用 compare --decisions 本文件 读回。")
    ws["A2"].font = Font(size=9, color="787878")
    head = ["特征编号", "来源权利要求", "技术特征", "必要性", "是否计入",
            "被控产品对应做法", "判定", "判定理由", "判定来源"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center")
    for i, r in enumerate(ctx["rows"], 5):
        vals = [r["label"], f"权利要求 {r['claim']}（{r['kind'] or '类型未填'}）", r["text"],
                r["need"], "是", r["prod"] or "—", r["dec"], r["why"], r["by"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=j in (3, 6, 8))
        if r["dec"] in ("D", "M"):
            ws.cell(i, 7).fill = PatternFill("solid", fgColor="F8CBAD")
        elif r["dec"] == "E":
            ws.cell(i, 7).fill = PatternFill("solid", fgColor="FFE699")
        else:
            ws.cell(i, 7).fill = PatternFill("solid", fgColor="E2EFDA")
    for j, w in enumerate([10, 18, 42, 12, 9, 34, 7, 48, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A5"

    ws2 = wb.create_sheet("结论")
    v = ctx["verdict"]
    ws2["A1"] = "比对结论（全面覆盖原则）"
    ws2["A1"].font = Font(bold=True, size=13)
    ws2["A3"] = "结论"
    ws2["B3"] = v["title"]
    ws2["B3"].font = Font(bold=True, size=12,
                          color="C00000" if v["state"] == "不落入" else "1F4E79")
    ws2["A4"] = "说明"
    ws2["B4"] = v["text"]
    ws2["A5"] = "统计"
    n = v["n"]
    ws2["B5"] = f"相同 {n['S']}、等同 {n['E']}、不同 {n['D']}、缺失 {n['M']}，共 {sum(n.values())} 项必要技术特征"
    ws2["A6"] = "基准"
    ws2["B6"] = f"权利要求 {ctx['sel']['no']}（{ctx['sel']['kind']}），共拆出 {len(ctx['scope'])} 项特征"
    row = 8
    ws2.cell(row, 1, "差异项").font = Font(bold=True)
    row += 1
    if v["diffs"]:
        for r in v["diffs"]:
            ws2.cell(row, 1, r["label"])
            ws2.cell(row, 2, DEC[r["dec"]])
            ws2.cell(row, 3, r["text"])
            ws2.cell(row, 4, r["why"])
            for j in (3, 4):
                ws2.cell(row, j).alignment = Alignment(wrap_text=True, vertical="top")
            row += 1
    else:
        ws2.cell(row, 1, "无——全部特征相同或等同")
        row += 1
    rs = row + 1
    ws2.cell(rs, 1, "提醒").font = Font(bold=True)
    ws2.cell(rs, 2, "全面覆盖原则：被控产品要具备权利要求的每一项必要技术特征才落入；"
                    "等同需逐项论证，不同/缺失成立即不落入。本表是初步材料，不是法律意见。")
    ws2.cell(rs, 2).alignment = Alignment(wrap_text=True, vertical="top")
    for j, w in enumerate([12, 22, 46, 40], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("特征分解")
    ws3.append([])
    ws3["A1"] = f"全部 {len(ctx['claims'])} 项权利要求的特征分解（口径：{ctx['split']}）"
    ws3["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["特征编号", "来源权利要求", "类型", "技术特征", "必要性", "是否计入本次比对"], 1):
        c = ws3.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
    for i, r in enumerate(ctx["feats"], 4):
        for j, val in enumerate([r["label"], f"第 {r['claim']} 项", r["kind"] or "类型未填",
                                 r["text"], r["need"], "是" if r["scope"] else "否"], 1):
            c = ws3.cell(i, j, val)
            c.alignment = Alignment(wrap_text=j == 4, vertical="top")
    for j, w in enumerate([10, 12, 10, 56, 12, 14], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    ws4 = wb.create_sheet("判定口径")
    for i, (a, b) in enumerate([
        ("S 相同", "被控产品的做法与特征在字面或技术上实质一致（不含等同）。"),
        ("E 等同", "字面不同，但手段、功能、效果基本相同，且本领域普通技术人员无需创造性劳动即可联想到；必须逐项论证。"),
        ("D 不同", "被控产品的做法与该特征存在实质差异，常见于改劣设计、规避设计。"),
        ("M 缺失", "被控产品材料里没有对应做法；「没写」不等于「没有」，要取证。"),
        ("全面覆盖", "被控产品要具备权利要求的每一项必要技术特征（相同或等同）才落入保护范围；任一项不同或缺失即不落入。"),
        ("机器初判", f"按字面相似度打分：≥{S_TH:.2f} 判相同，≥{E_TH:.2f} 判等同，其余判不同；没有对应做法的判缺失。只给起点，必须人工复核。"),
        ("免责", DISCLAIM),
    ], 1):
        ws4.cell(i, 1, a).font = Font(bold=True)
        ws4.cell(i, 2, b).alignment = Alignment(wrap_text=True, vertical="top")
    ws4.column_dimensions["A"].width = 12
    ws4.column_dimensions["B"].width = 96
    wb.save(str(out))


# ---------- 命令 ----------

def resolve_inputs(a, need_features=True):
    claims = Path(a.claims).expanduser() if getattr(a, "claims", None) else None
    feats = Path(a.features).expanduser() if getattr(a, "features", None) else None
    for x in (getattr(a, "files", None) or []):
        f = Path(x).expanduser()
        if not f.is_file():
            raise hk.UserError(f"找不到文件：{x}")
        kind = looks_like(f)
        if kind == "claims" and claims is None:
            claims = f
        elif kind == "features" and feats is None:
            feats = f
        elif claims is None:
            claims = f
        elif feats is None:
            feats = f
        else:
            raise hk.UserError(f"多给了文件：{x}。compare 只要两张表——权利要求表、产品特征表")
    if claims is None:
        raise hk.UserError("没给权利要求表：写 compare 权利要求.xlsx 产品特征.xlsx，"
                           "或者 --claims 权利要求.xlsx --features 产品特征.xlsx")
    for f in (claims, feats):
        if f is not None and not f.is_file():
            raise hk.UserError(f"找不到文件：{f}")
        if f is not None and f.suffix.lower() not in (".xlsx", ".xlsm", ".csv", ".xls"):
            raise hk.UserError(f"{f.name} 不是 Excel 或 CSV：只认 .xlsx、.xlsm、.csv")
    if need_features and feats is None:
        raise hk.UserError("没给产品特征表：比对要有「被控产品对应做法」这一列的那张表")
    return claims, feats


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    d = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    d.mkdir(parents=True, exist_ok=True)

    rows = [
        (1, "独立", "一种拖地机器人的拖布自清洁装置，包括基座、设置在所述基座上的清洗槽和刮条，"
                    "其特征在于，所述清洗槽的底部设有排水口；所述刮条沿所述清洗槽的宽度方向设置；"
                    "所述拖布在所述清洗槽内转动时与所述刮条接触，将所述拖布上的污水挤出并经所述排水口排出；"
                    "所述基座上还设有清水箱，所述清水箱通过水泵与所述清洗槽连通。"),
        (2, "从属", "根据权利要求1所述的拖布自清洁装置，其特征在于，所述刮条的高度为3mm至8mm。"),
        (None, "从属", "根据权利要求1所述的拖布自清洁装置，其特征在于，所述排水口处设有可拆卸的滤网。"),
        (4, "从属", "根据权利要求1至3中任一项所述的拖布自清洁装置，其特征在于，所述拖布为圆盘状拖布，"
                    "所述刮条由硅胶制成。"),
        (5, "独立", "一种拖布自清洁方法，采用权利要求1至4中任一项所述的装置，其特征在于，"
                    "包括以下步骤：S1、拖地机器人回到所述基座，所述拖布位于所述清洗槽内；"
                    "S2、所述水泵向所述清洗槽喷水，同时所述拖布转动；"
                    "S3、停止喷水，所述拖布继续转动30秒至60秒。"),
    ]
    out1 = hk.new_path(d / "权利要求示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "权利要求"
    ws["A1"] = "示例：拖地机器人拖布自清洁（数字和内容都是编的，只用来试 check / compare）"
    ws["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["权利要求号", "类型（独立/从属）", "条文"], 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(rows, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j == 3:
                c.alignment = Alignment(wrap_text=True, vertical="top")
    for j, w in enumerate([12, 16, 96], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    ws2 = wb.create_sheet("说明")
    for i, t in enumerate([
        "这份示例是编的，只用来试 check 和 compare，不是真实案件。",
        "故意留了 2 处问题：第 3 项权利要求没填编号；产品特征表只有 3 条，比独立权利要求拆出的特征少。",
        "权利要求号：填 1、2、3…；类型只填「独立」或「从属」；条文照权利要求书抄，一句话一项。",
        "一项权利要求里的各个技术特征用分号隔开，特征拆得越清楚，后面的对照越准。",
    ], 1):
        ws2.cell(i, 1, t)
    ws2.cell(1, 1).font = Font(bold=True)
    ws2.column_dimensions["A"].width = 100
    wb.save(str(out1))

    feats = [
        (1, "清洗槽底部开了排水孔，污水从排水孔流走"),
        (2, "刮条横跨清洗槽，沿宽度方向布置"),
        (3, "用旋转的毛刷辊代替刮条，把拖布上的水挤掉，水沿排水槽流走"),
    ]
    out2 = hk.new_path(d / "产品特征示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "产品特征"
    ws["A1"] = "示例：被控产品（某品牌拖地机器人）的做法（编的，只用来试 compare）"
    ws["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["特征编号", "被控产品对应做法"], 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(feats, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j == 2:
                c.alignment = Alignment(wrap_text=True, vertical="top")
    for j, w in enumerate([12, 80], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    wb.save(str(out2))

    print(f"已存：{out1}")
    print(f"已存：{out2}")
    print("这份示例故意留了 2 处问题：")
    print("  · 权利要求第 3 项没填编号（check 会报出来）")
    print("  · 产品特征只有 3 条，比独立权利要求拆出的特征少（check 会报数量不匹配）")
    print("\n接着跑：check 权利要求示例.xlsx 产品特征示例.xlsx")
    print("　　　　compare 权利要求示例.xlsx 产品特征示例.xlsx")
    return 0


def check_claims(claims, product=None, mode="auto"):
    """返回问题列表 [(级别, 代码, 说明, 建议)]，级别：✘ 要改、⚠ 提醒。"""
    out = []
    if not claims:
        out.append(("✘", "empty_table", "权利要求表里一条都没有", "把权利要求书里的每一项抄进表里，一项一行"))
        return out
    nos = {}
    for c in claims:
        if c["no"] is None:
            out.append(("✘", "no_number", f"第 {c['row']} 行没有权利要求编号",
                        "填上项号（1、2、3…），没有编号后面对不上"))
        else:
            nos.setdefault(c["no"], []).append(c["row"])
        if not c["text"]:
            out.append(("✘", "empty_text", f"第 {c['row']} 行（第 {c['no']} 项）条文是空的",
                        "把权利要求的内容填进「条文」列"))
        elif len(c["text"]) < 8:
            out.append(("⚠", "short_text", f"第 {c['row']} 行（第 {c['no']} 项）条文只有 {len(c['text'])} 个字",
                        "确认没抄漏"))
        if c["kind"] is None:
            out.append(("✘", "type_unknown",
                        f"第 {c['row']} 行（第 {c['no']} 项）的类型「{c['type_raw']}」认不出",
                        "只填「独立」或「从属」；条文里有「根据权利要求」的通常是从属"))
        elif c.get("has_type_col") and not norm(c["type_raw"]):
            out.append(("⚠", "type_empty",
                        f"第 {c['row']} 行（第 {c['no']} 项）没填类型，按条文推断为「{c['kind']}」",
                        "补上「独立」或「从属」，多项独权/多项从属靠这个分开"))
    dup = [n for n, rs in nos.items() if len(rs) > 1]
    for n in sorted(dup):
        out.append(("✘", "dup_no", f"第 {n} 项出现了 {len(nos[n])} 次（第 {'、'.join(map(str, nos[n]))} 行）",
                    "一项只能有一个编号，改掉重复的"))
    if nos:
        lo, hi = min(nos), max(nos)
        gap = [n for n in range(lo, hi + 1) if n not in nos]
        if gap:
            out.append(("⚠", "gap", f"编号从 {lo} 到 {hi} 中间缺 {('、'.join(map(str, gap)))}",
                        "确认是抄漏还是本来就没有；缺号会影响引用关系"))
        order = [c["no"] for c in claims if c["no"] is not None]
        if order != sorted(order):
            out.append(("⚠", "order", "编号不是从大到小按顺序排的（现在是 " + "、".join(map(str, order)) + "）",
                        "按项号排一下，比对和画关系时更清楚"))
    if not any(c.get("has_type_col") for c in claims):
        ni = sum(1 for c in claims if c["kind"] == "独立")
        nd = sum(1 for c in claims if c["kind"] == "从属")
        out.append(("⚠", "type_missing",
                    f"表里没有「类型」列，按条文里的引用关系推断（独立 {ni} 项、从属 {nd} 项）",
                    "加一列「类型（独立/从属）」更稳，多项从属、引用写错时能一眼看出来"))
    indep = [c for c in claims if c["kind"] == "独立"]
    if not indep:
        out.append(("✘", "no_indep", "一项独立权利要求都没有（独权缺失）",
                    "全面覆盖原则比对的就是独权，至少要有一项独立权利要求"))
    if claims[0]["kind"] == "从属":
        out.append(("✘", "first_dep", f"第 1 项是从属权利要求（{claims[0]['text'][:16]}…）",
                    "权利要求书第 1 项应当是独立权利要求"))
    if len(indep) > 1:
        out.append(("⚠", "multi_indep", f"有 {len(indep)} 项独立权利要求（" +
                    "、".join(str(c["no"]) for c in indep) + "）",
                    "比对时一次比一项，用 --claim 指定；多项独权还要注意单一性"))
    if product is not None and indep:
        if not product:
            out.append(("✘", "feat_empty", "产品特征表里一条都没有", "把被控产品的做法按特征一条条填进去"))
        else:
            base = indep[0]
            nf = len(split_claim(base["text"], mode))
            if len(product) < nf:
                out.append(("✘", "feat_short",
                            f"产品特征只有 {len(product)} 条，比第 {base['no']} 项独立权利要求拆出的 {nf} 项特征少",
                            f"逐条对着独权的 {nf} 项特征补产品做法；确实没有的写「无」或「不具备该结构」，"
                            f"不要空着"))
            pnos = [p["no"] for p in product if p["no"]]
            pdup = {n for n in pnos if pnos.count(n) > 1}
            if pdup:
                out.append(("⚠", "feat_dup", "产品特征的编号重复：" + "、".join(sorted(pdup)), "改成不重复的编号"))
    return out


def show_issues(issues):
    for lv, _code, msg, tip in issues:
        print(f"  {lv} {msg}" + (f"（{tip}）" if tip else ""))


def cmd_check(a):
    claims_f, feat_f = None, None
    if getattr(a, "claims", None) or getattr(a, "features", None) or getattr(a, "files", None):
        claims_f, feat_f = resolve_inputs(a, need_features=False)
        claims = read_claims(claims_f)
        print(f"【{claims_f.name}】读到 {len(claims)} 项权利要求")
        product = None
        if feat_f:
            product = read_features(feat_f)
            print(f"【{feat_f.name}】读到 {len(product)} 条产品特征")
        print("")
        issues = check_claims(claims, product, a.split)
        if not issues:
            print("  没发现问题，可以 compare。")
            return 0
        show_issues(issues)
        nbad = sum(1 for i in issues if i[0] == "✘")
        nwarn = len(issues) - nbad
        print("")
        print(f"结论：{nbad} 处要改、{nwarn} 处提醒。" + ("改完再 compare。" if nbad else "可以 compare，提醒的地方顺手看一下。"))
        return 2 if nbad else 0

    print("自检：用内置算例检查拆特征和检查规则")
    bad = 0

    def case(name, cond, got=""):
        nonlocal bad
        if cond:
            print(f"  ✔ {name}")
        else:
            print(f"  ✘ {name}：{got}")
            bad += 1

    def mk(rows, kinds=("独立",)):
        out = []
        for i, (no, kind, text) in enumerate(rows, 3):
            out.append({"row": i, "no": no, "no_raw": "" if no is None else no,
                        "type_raw": kind or "",
                        "kind": kind_of(kind, text) if kind else kind_of("", text),
                        "text": text, "has_type_col": True})
        return out

    good = mk([(1, "独立", "一种杯子，包括杯体和杯盖，其特征在于，所述杯体内设有滤网；所述杯盖设有密封圈。"),
               (2, "从属", "根据权利要求1所述的杯子，其特征在于，所述滤网可拆卸。")])
    codes = [i[1] for i in check_claims(good)]
    case("正常的权利要求表没有硬问题", codes == [], codes)

    dup = mk([(1, "独立", "一种杯子，包括杯体。"), (1, "从属", "根据权利要求1所述的杯子，所述杯体为玻璃。")])
    case("编号重复能查出来", "dup_no" in [i[1] for i in check_claims(dup)])

    nono = mk([(1, "独立", "一种杯子，包括杯体。"), (None, "从属", "根据权利要求1所述的杯子，所述杯体为玻璃。")])
    case("编号缺失能查出来", "no_number" in [i[1] for i in check_claims(nono)])

    dep = mk([(1, "从属", "根据权利要求9所述的方法，所述步骤还包括烘干。")])
    case("没有独权能查出来", "no_indep" in [i[1] for i in check_claims(dep)])

    weird = mk([(1, "待定", "一种杯子，包括杯体。")])
    case("类型认不出能查出来", "type_unknown" in [i[1] for i in check_claims(weird)])

    prod = [{"row": 3, "no": "1", "text": "杯体内有滤网"}]
    case("产品特征少于独权特征能查出来",
         "feat_short" in [i[1] for i in check_claims(good, prod)])

    t = "一种拖地机器人，包括基座、清洗槽和刮条；所述清洗槽的底部设有排水口。"
    case("auto 按分号拆成 2 段", len(split_claim(t, "auto")) == 2, split_claim(t, "auto"))
    case("顿号枚举拆开", len(split_claim("包括甲部件、乙部件、丙部件、丁部件", "auto")) >= 4)
    case("semi 不拆顿号", len(split_claim("包括甲部件、乙部件、丙部件、丁部件", "semi")) == 1)
    case("num 按编号拆",
         len(split_claim("（1）甲部件；（2）乙部件", "num")) == 2, split_claim("（1）甲部件；（2）乙部件", "num"))
    case("line 按行拆", len(split_claim("一、甲部件\n二、乙部件", "line")) == 2)
    case("判定值认得中文", parse_dec("相同") == "S" and parse_dec("缺失") == "M" and parse_dec("x") is None)
    case("优选开头算可选", need_of("优选地，所述刮条由硅胶制成") == "可选"
         and need_of("所述刮条沿宽度方向设置") == "必要技术特征")

    if bad:
        print(f"结论：{bad} 个算例不对，先别用。")
        return 2
    print("结论：拆分和检查规则正常，可以 sample / compare。")
    print(f"（{DISCLAIM}）")
    return 0


def cmd_compare(a):
    claims_f, feat_f = resolve_inputs(a)
    claims = read_claims(claims_f)
    product = read_features(feat_f)
    if not claims:
        raise hk.UserError(f"【{claims_f.name}】里一条权利要求都没有：先把权利要求书抄进「条文」列")
    if not product:
        raise hk.UserError(f"【{feat_f.name}】里一条产品特征都没有：把被控产品对应做法填进「产品特征」列，"
                           f"确实没有的写「无」")
    print(f"读取 {claims_f.name}：{len(claims)} 项权利要求"
          f"（独立 {sum(1 for c in claims if c['kind'] == '独立')}、从属 {sum(1 for c in claims if c['kind'] == '从属')}" +
          (f"、类型未填 {sum(1 for c in claims if c['kind'] is None)}" if any(c["kind"] is None for c in claims) else "") + "）")
    print(f"读取 {feat_f.name}：{len(product)} 条产品特征")
    fixed = fill_numbers(claims)
    for row, n in fixed:
        print(f"  ⚠ 第 {row} 行没编号，先按顺序当作第 {n} 项（建议回表里补上编号）")

    sel, chain, warns = select_claim(claims, a.claim)
    for w in warns:
        print(f"  ⚠ {w}")
    feats = decompose(claims, a.split)
    for f in feats:
        f["scope"] = f["ci"] in chain
    scope = [f for f in feats if f["scope"]]
    print(f"比对基准：权利要求 {sel['no']}（{sel['kind']}）；拆出 {len(scope)} 项特征参与比对")

    rows = judge(scope, product)
    if a.decisions:
        n = apply_decisions(rows, a.decisions)
        print(f"读回人工判定 {n} 条（{Path(a.decisions).name}）")
        if n == 0:
            print("  ⚠ 一条都没对上：特征编号和这次的比对基准不一致（是不是换了 --claim？），本次全用机器初判")
        elif n < len(rows):
            print(f"  ⚠ 只对上 {n} 条，另外 {len(rows) - n} 条还是机器初判")
    missing = [r for r in rows if r["dec"] is None]
    if missing:
        raise hk.UserError("有特征没打上判定：" + "、".join(r["label"] for r in missing) +
                           "。用 --decisions 读回的表里，判定列要填 S/E/D/M")

    v = verdict(rows)
    counts = v["n"]
    print(f"\n判定：相同 {counts['S']}、等同 {counts['E']}、不同 {counts['D']}、缺失 {counts['M']}")
    print(f"结论：{v['title']}")
    print(f"  {v['text']}")
    for r in v["diffs"]:
        print(f"  差异项 {r['label']}（{DEC[r['dec']]}）：{r['why']}")

    d = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    d.mkdir(parents=True, exist_ok=True)
    out_x = hk.new_path(d / "特征对照表.xlsx")
    out_w = hk.new_path(d / "案例报告.docx")
    ctx = {"meta": {"title": a.title, "patent_no": a.patent_no, "patent_name": a.patent_name,
                    "owner": a.owner, "accused": a.accused, "product": a.product, "note": a.note},
           "sel": sel, "claims": claims, "feats": feats, "scope": scope, "chain": chain,
           "rows": rows, "verdict": v, "split": a.split,
           "src": [claims_f.name, feat_f.name] + ([Path(a.decisions).name] if a.decisions else [])}
    write_compare_xlsx(out_x, ctx)
    docx_report(out_w, ctx)
    print(f"\n已存：{out_x}")
    print(f"已存：{out_w}")
    print("可以在 Excel 的「判定」「判定理由」两列改，再用 compare ... --decisions 特征对照表.xlsx 读回来。")
    print(f"（{DISCLAIM}）")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读权利要求表、产品特征表，能写特征对照表")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写案例报告 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print(f"拆分口径：auto（分号/顿号/编号）、semi、dun、line、num；判定阈值 S≥{S_TH:.2f}、E≥{E_TH:.2f}，其余判不同")
    print("这个技能在本机运行：不联网、不用 Key、不上传案情材料，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="pc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("sample", help="造一份权利要求示例和产品特征示例（故意留 2 处问题）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")

    for name, helptext in (("check", "查权利要求和产品特征表的问题"),
                           ("compare", "主命令：拆特征、逐一比对、出对照表和案例报告")):
        c = s.add_parser(name, help=helptext)
        c.add_argument("files", nargs="*", help="权利要求表、产品特征表（顺序不限，按表头自动认）")
        c.add_argument("--claims", help="权利要求表（.xlsx / .csv）")
        c.add_argument("--features", help="被控产品特征表（.xlsx / .csv）")
        c.add_argument("--split", default="auto", choices=SPLIT_MODES,
                       help="拆特征的口径：auto（默认，分号/顿号/编号）、semi、dun、line、num")
    c = s.choices["compare"]
    c.add_argument("--claim", type=int, help="拿哪一项权利要求做基准（默认第一项独立权利要求）")
    c.add_argument("--decisions", help="读回人工改过的特征对照表（.xlsx）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")
    c.add_argument("--title", help="案件名称")
    c.add_argument("--patent-no", help="专利号")
    c.add_argument("--patent-name", help="专利名称")
    c.add_argument("--owner", help="专利权人")
    c.add_argument("--accused", help="被控侵权方")
    c.add_argument("--product", help="被控产品名称/型号")
    c.add_argument("--note", help="备注（一句话说明本次比对的目的）")

    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "compare": cmd_compare}, argv)


if __name__ == "__main__":
    sys.exit(main())
