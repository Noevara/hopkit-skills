"""权利要求书：拆出每一项权利要求，分独立和从属，核对编号、引用关系（引用在后的、引用自己、多项从属的写法和再被多项从属引用）、主题名称前后一致、一项一句话、「所述」有没有引用基础、不清楚的用语、引用说明书和附图、项数和附加费。"""
from __future__ import annotations

import re

import hk_route as hk

NUM = re.compile(r"^\s*(\d{1,3})\s*[.．、]\s*")
REF = re.compile(r"(?:根据|按照|依据|如)?\s*权利要求\s*([\d\s、,，或和及至到\-~～—]+?)\s*(?:中任一项|中任意一项|任一项|中的任一项|中任一)?\s*(?:所述|所限定|所记载)的?")
FEAT = re.compile(r"其特征在于|其特征是|特征在于")
VAGUE = [
    (r"例如|比如|譬如", "例如"),
    (r"最好是?|尤其是|特别是|优选地?|更优选|较佳地?", "最好、优选"),
    (r"必要时|如有必要|需要时", "必要时"),
    (r"(?:大约|约为|约\s*\d|左右|大概|上下浮动|近似)", "约、左右"),
    (r"基本上|大体上|实质上", "基本上"),
    (r"(?<=[一-鿿])等(?=[。，；,;、）)]|$)", "……等"),
    (r"或类似|类似物|之类", "类似"),
    (r"高温|低温|高压|低压|厚|薄|强|弱|大量|少量|较大|较小|很大|很小|显著", "相对的说法（高温、较大）"),
]
PLACE = re.compile(r"×{2,}|[xX]{3,}|_{3,}|某某|【[^】]{0,12}】|TODO|待补充|\?\?", re.I)
PRODUCT = r"装置|设备|系统|机构|结构|组件|器|机|仪|电路|芯片|模块|材料|组合物|化合物|产品|终端|介质|车|架|件|体|剂|膜|板|管|头|座|罩|盒|箱|电池|服务器"
METHOD = r"方法|工艺|用途|流程|步骤|制备|检测方法|控制方法"
FEE = 150


def chars(s):
    return len(re.sub(r"\s", "", s or ""))


def parse_refs(s):
    """「1或2」「1至3」「1-3中任一项」→ ([1,2,3], 方式)"""
    s = s.strip()
    out = []
    for a, b in re.findall(r"(\d+)\s*(?:至|到|-|~|～|—)\s*(\d+)", s):
        out += list(range(int(a), int(b) + 1))
    s2 = re.sub(r"(\d+)\s*(?:至|到|-|~|～|—)\s*(\d+)", " ", s)
    out += [int(x) for x in re.findall(r"\d+", s2)]
    way = "和" if re.search(r"和|及|、|,|，", s) and not re.search(r"或|至|到|-|~|～|—", s) else "或"
    return sorted(set(out)), way


class Claim:
    def __init__(self, no, text, raw_no=""):
        self.no = no
        self.raw_no = raw_no
        self.text = text.strip()
        m = REF.search(self.text[:80])
        self.refs, self.way, self.ref_raw = [], "", ""
        if m and re.match(r"\s*(?:根据|按照|依据|如)?\s*权利要求", self.text):
            self.refs, self.way = parse_refs(m[1])
            self.ref_raw = m[0]
        self.dep = bool(self.refs)
        self.subject = subject(self.text, m if self.dep else None)
        self.kind = kind(self.subject)

    @property
    def multi(self):
        return len(self.refs) > 1


def subject(t, m=None):
    if m:
        s = t[m.end():]
    else:
        s = re.sub(r"^\s*(?:一种|一个|一类)", "", t)
    s = re.split(r"[，,：:；;。]|其特征|包括|包含|由|用于|，", s, 1)[0]
    return s.strip()[:30]


def kind(subj):
    if re.search(METHOD + r"$|" + METHOD, subj[-6:] if subj else ""):
        return "方法"
    if re.search(PRODUCT, subj or ""):
        return "产品"
    return ""


def parse(text):
    lines = [re.sub(r"^#+\s*", "", x.rstrip()) for x in (text or "").splitlines()]
    lines = [x for x in lines if x.strip() and not re.fullmatch(r"\s*权\s*利\s*要\s*求\s*书\s*", x)]
    if not lines:
        raise hk.UserError("文件是空的")
    claims, cur = [], None
    for x in lines:
        m = NUM.match(x)
        if m:
            if cur:
                claims.append(cur)
            cur = [int(m[1]), x[m.end():], m[0].strip()]
        elif cur:
            cur[1] += "\n" + x.strip()
        else:
            cur = [0, x.strip(), ""]
    if cur:
        claims.append(cur)
    if not any(c[0] for c in claims):
        raise hk.UserError("没找到编号：每一项权利要求写成「1. 一种……」「2. 根据权利要求1所述的……」")
    return [Claim(n, t, r) for n, t, r in claims]


def chain(cs, c, seen=None):
    """c 引用的所有在前的权利要求（含间接引用）"""
    seen = seen if seen is not None else set()
    by = {x.no: x for x in cs}
    for r in c.refs:
        if r in by and r not in seen and r < c.no:
            seen.add(r)
            chain(cs, by[r], seen)
    return seen


SUOSHU_STOP = re.compile(r"[，,。；;：:、（(）)\s]|的|与|和|及|或|在|上|下|中|内|外|之间|为|是|设置|设于|连接|通过|用于|包括|采用|位于|固定|安装|具有|朝向|靠近|远离|沿|对|将|被|由|以|并|且|还|至少|分别|一端|另一端|两端|一侧|另一侧|上方|下方|表面")


def antecedent(cs):
    """「所述X」在本项前文和引用链上的权利要求里没出现过"""
    out = []
    by = {x.no: x for x in cs}
    for c in cs:
        ctx = chain(cs, c)
        if not c.dep:
            for m in re.finditer(r"权利要求\s*([\d\s、,，或和及至到\-~～—]+)", c.text):
                for r in parse_refs(m[1])[0]:
                    if r in by and r < c.no:
                        ctx |= {r} | chain(cs, by[r])
        prev = "".join(by[r].text for r in sorted(ctx))
        for m in re.finditer(r"所述(?:的)?([一-鿿A-Za-z0-9]{2,14})", c.text):
            if c.dep and m.start() < len(c.ref_raw) + 20 and c.text[:m.start()].count("所述") == 0 and c.ref_raw and c.ref_raw in c.text[:m.end()]:
                continue
            word = SUOSHU_STOP.split(m[1], 1)[0]
            if len(word) < 2:
                continue
            before = prev + c.text[:m.start()]
            ok = any(word[:k] in before for k in range(len(word), 1, -1)) or any(word[-k:] in before for k in range(len(word), 1, -1))
            if not ok:
                out.append((c.no, word[:6]))
    return out


def check(cs, utility=False):
    out = []
    nos = [c.no for c in cs]
    by = {}
    for c in cs:
        by.setdefault(c.no, c)
    n = len(cs)
    # 编号
    if 0 in nos:
        out.append(("✘", "第一项前面有没编号的文字", "每一项都以「1.」「2.」这样的编号开头；标题「权利要求书」单独一行"))
    real = [x for x in nos if x]
    if real and real != list(range(1, len(real) + 1)):
        dup = sorted({x for x in real if real.count(x) > 1})
        gap = [i for i in range(1, max(real) + 1) if i not in real]
        msg = "编号" + ("重复：" + "、".join(map(str, dup)) if dup else "") + ("；" if dup and gap else "") + ("缺：" + "、".join(map(str, gap[:5])) if gap else "")
        if not dup and not gap:
            msg = "编号顺序不对"
        out.append(("✘", msg, "从 1 开始按顺序连续编号"))
    fmts = {re.sub(r"\d+", "N", c.raw_no) for c in cs if c.raw_no}
    if len(fmts) > 1:
        out.append(("提醒", f"编号写法不统一：{'、'.join(sorted(fmts))}", "统一写成「1.」"))
    if cs and cs[0].dep:
        out.append(("✘", "第 1 项是从属权利要求", "第 1 项要写独立权利要求：「1. 一种……，其特征在于，……。」"))
    # 一项一句话
    for c in cs:
        body = c.text.rstrip()
        if not body.endswith("。"):
            out.append(("✘", f"第 {c.no} 项结尾不是句号", "每一项权利要求只在最后用一个句号"))
        inner = body[:-1].count("。") if body.endswith("。") else body.count("。")
        if inner:
            out.append(("✘", f"第 {c.no} 项中间有 {inner} 个句号", "一项权利要求只能是一句话，中间用逗号、分号、冒号"))
        if len(FEAT.findall(c.text)) > 1:
            out.append(("提醒", f"第 {c.no} 项写了两次「其特征在于」", "一项里只写一次"))
    # 引用
    multi_nos = {c.no for c in cs if c.multi}
    for c in cs:
        if not c.dep:
            if re.search(r"权利要求\s*\d", c.text) and not re.search(r"(?:采用|使用|利用|应用|通过|基于|由|用)\s*(?:根据|如)?\s*权利要求\s*\d", c.text):
                out.append(("提醒", f"第 {c.no} 项中间提到了别的权利要求", "引用写在开头「根据权利要求 X 所述的……」；独立权利要求引用别的权利要求（比如「用权利要求 1 的装置的方法」）要确认是故意这么写"))
            continue
        bad = [r for r in c.refs if r >= c.no]
        if c.no in c.refs:
            out.append(("✘", f"第 {c.no} 项引用了自己", "改成引用在前的权利要求"))
        elif bad:
            out.append(("✘", f"第 {c.no} 项引用了在后的权利要求 {'、'.join(map(str, bad))}", "从属权利要求只能引用在前的权利要求"))
        miss = [r for r in c.refs if r not in by and r < c.no]
        if miss:
            out.append(("✘", f"第 {c.no} 项引用的权利要求 {'、'.join(map(str, miss))} 不存在", ""))
        if c.multi:
            if c.way == "和":
                out.append(("✘", f"第 {c.no} 项「{c.ref_raw.strip()}」不是择一引用", "多项从属要写成「根据权利要求 1 或 2 所述的」或「根据权利要求 1–3 中任一项所述的」，不能写「1 和 2」"))
            base = [r for r in c.refs if r in multi_nos]
            if base:
                out.append(("✘", f"第 {c.no} 项是多项从属，又引用了多项从属的第 {'、'.join(map(str, base))} 项",
                            "多项从属权利要求不能作为另一项多项从属权利要求的基础（专利法实施细则）；改成只引用其中一项，或者拆开写"))
        refs = [by[r] for r in c.refs if r in by and r < c.no]
        if refs:
            heads = {(r.subject if not r.dep else root(cs, r).subject) for r in refs}
            heads = {h for h in heads if h}
            if c.subject and heads and not any(h.endswith(c.subject) or c.subject.endswith(h) or h in c.subject or c.subject in h for h in heads):
                out.append(("提醒", f"第 {c.no} 项主题名称「{c.subject}」和引用的「{'、'.join(sorted(heads))}」不一致",
                            "从属权利要求的主题名称和被引用的权利要求一致，比如都写「清洁机器人」"))
            ks = {root(cs, r).kind for r in refs}
            if c.kind and ks - {""} and c.kind not in ks:
                out.append(("提醒", f"第 {c.no} 项是{c.kind}，引用的是{'、'.join(ks - {''})}权利要求", "产品和方法要分开写独立权利要求；确认是不是想写成新的独立权利要求"))
    # 独立权利要求
    ind = [c for c in cs if not c.dep and c.no]
    for c in ind:
        if not re.match(r"\s*(?:一种|一类|一个|用于)", c.text) and not re.search(r"权利要求\s*\d", c.text):
            out.append(("提醒", f"第 {c.no} 项独立权利要求没以「一种」开头", "独立权利要求开头写主题名称：「一种……装置」「一种……方法」"))
        if not FEAT.search(c.text) and chars(c.text) > 40:
            out.append(("提醒", f"第 {c.no} 项独立权利要求没写「其特征在于」", "一般写成前序部分（和现有技术共有的特征）+「其特征在于」+ 特征部分；确实不适合两段式的可以不分"))
        if chars(c.text) > 600:
            out.append(("提醒", f"第 {c.no} 项独立权利要求 {chars(c.text)} 字", "独立权利要求只写解决问题必不可少的技术特征，写得越多保护范围越小；次要特征挪到从属权利要求"))
        if c.kind == "方法" and not re.search(r"步骤|S\d|包括[：:]|依次|然后|之后|将|对", c.text):
            out.append(("提醒", f"第 {c.no} 项方法权利要求没写步骤", "方法权利要求写清楚各个步骤：「包括以下步骤：S1……；S2……。」"))
    if len(ind) > 4:
        out.append(("提醒", f"有 {len(ind)} 项独立权利要求", "独立权利要求多了要考虑单一性：几项发明之间要有相同或者相应的特定技术特征，不然审查时会被要求分案"))
    # 用语
    for c in cs:
        hits = []
        for pat, name in VAGUE:
            if re.search(pat, c.text):
                hits.append(name)
        if hits:
            out.append(("提醒", f"第 {c.no} 项有可能不清楚的用语：{'、'.join(hits[:4])}", "权利要求里不写「例如」「最好」「必要时」这类说法；「约」「高温」这类相对的说法要有明确的范围或者说明书里有标准"))
        if re.search(r"如说明书|说明书中|如图\s*\d|附图\s*\d\s*所示|如实施例", c.text):
            out.append(("✘", f"第 {c.no} 项引用了说明书或附图", "权利要求要自己把技术特征写出来，除非绝对必要，不写「如说明书……所述」「如图 1 所示」"))
        if re.search(r"[A-Za-z]+(?:®|™)|商标|牌(?=[的型])", c.text):
            out.append(("提醒", f"第 {c.no} 项可能用了商标或商品名", "写成通用的技术名称"))
        if re.search(r"(?<![\d.])\d+\s*[～~\-—]\s*\d+\s*(?:mm|cm|m|℃|°C|%|kg|g|ml|mL|MPa|Pa|V|A|Hz|nm|μm)", c.text):
            out.append(("提醒", f"第 {c.no} 项数值范围用了「~」「-」", "写成「10mm～20mm」两端都带单位，或者「10mm 至 20mm」"))
    for no, w in antecedent(cs)[:6]:
        out.append(("提醒", f"第 {no} 项「所述{w}」前面没出现过", "第一次出现写「一个……」「……的……」，后面再用「所述……」；也可能是名称前后写得不一样，统一一下"))
    ph = sorted({m[0] for c in cs for m in PLACE.finditer(c.text)})
    if ph:
        out.append(("✘", f"还有没填的地方：{'、'.join(ph[:5])}", ""))
    if utility:
        bad = [c.no for c in cs if c.kind == "方法" or re.search(r"组合物|化合物|配方|制备方法|用途", c.subject)]
        if bad:
            out.append(("✘", f"实用新型写了方法、组合物或用途：第 {'、'.join(map(str, bad))} 项", "实用新型只保护产品的形状、构造；方法、配方要申请发明专利"))
    # 项数
    if n > 10:
        out.append(("提醒", f"共 {n} 项，超过 10 项", f"第 11 项起每项加收权利要求附加费（现行每项 {FEE} 元，共约 {(n - 10) * FEE} 元），以国家知识产权局收费标准为准"))
    if n and all(not c.dep for c in cs) and n > 1:
        out.append(("提醒", "全是独立权利要求，没有从属权利要求", "从属权利要求是备用的退路：独立权利要求被驳回时，可以把从属的特征合进去"))
    if len(ind) == 1 and n < 4:
        out.append(("提醒", f"只有 {n} 项", "一般写 1 项独立 + 5–9 项从属，把说明书里重要的可选结构、参数、材料都写成从属权利要求"))
    return out


def root(cs, c):
    by = {x.no: x for x in cs}
    seen = set()
    while c.dep and c.refs and c.refs[0] in by and c.refs[0] < c.no and c.no not in seen:
        seen.add(c.no)
        c = by[c.refs[0]]
    return c


def tree(cs):
    """[(层级, 权利要求)]"""
    out = []
    kids = {}
    for c in cs:
        for r in (c.refs[:1] if c.dep else []):
            kids.setdefault(r, []).append(c)

    def walk(c, lv, seen):
        out.append((lv, c))
        for k in kids.get(c.no, []):
            if k.no not in seen:
                seen.add(k.no)
                walk(k, lv + 1, seen)
    seen = set()
    for c in cs:
        if not c.dep:
            seen.add(c.no)
            walk(c, 0, seen)
    for c in cs:
        if c.no not in seen:
            out.append((0, c))
    return out
