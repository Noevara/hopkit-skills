"""文种与规范检查。每条结果：级别（✗ 必须改 / ⚠ 建议改 / ？ 需人工确认）、检查项、位置、说明、依据。

规则和依据的完整说明见 references/doc_rules.md。没有明确条文依据的只给「建议」。
"""
from __future__ import annotations

import re
from dataclasses import dataclass

from gwparse import ATTACH_CONT, CN, DATE_ANY, DATE_LOOSE, DATE_PLACEHOLDER, H_RE, clean, doc_type_of

TL = "《党政机关公文处理工作条例》"
GB = "GB/T 9704—2012"
FAIL, WARN, ASK = "✗", "⚠", "？"
LEVEL_CN = {FAIL: "✗ 必须改", WARN: "⚠ 建议改", ASK: "需人工确认"}

ASK_PHRASES = re.compile(r"妥否|当否|是否妥当|可否|请批示|请审批|请批准|请予批准|请予审批|请审示|请审定|请予审定|请予批复|请批复|请予支持|以上请示")
REPORT_BAD = re.compile(r"妥否|当否|请批示|请审批|请批准|请予批准|请予审批|请予批复|请批复|是否可行，请")
LETTER_END = re.compile(r"特此函告|特此函达|特此函复|特此复函|此复|请予函复|请函复|盼复|望函复|请复函|特此致函|为盼|请予支持|请予协助|望予支持|敬请|特此函")
REQUEST_SENT = re.compile(r"(申请|请求|恳请|拟请|建议|请).{0,30}(批准|拨付|增加|购置|解决|支持|同意|审批|划拨|追加|调整|核拨|新增)")
PERSON_RE = re.compile(r"(校长|书记|院长|主任|处长|部长|局长|同志|老师|领导)$")
PLACEHOLDER = "【待填写】"


@dataclass
class Finding:
    level: str
    item: str
    where: str
    detail: str
    basis: str


def cn2int(s):
    s = s.strip()
    if s.isdigit():
        return int(s)
    if s == "十":
        return 10
    if s.startswith("十"):
        return 10 + CN.index(s[1]) + 1
    if "十" in s:
        a, b = s.split("十")
        return (CN.index(a) + 1) * 10 + (CN.index(b) + 1 if b else 0)
    return CN.index(s) + 1 if s and s in CN else None


def seq_of(text, lv):
    m = re.match(r"^[（(]?([一二三四五六七八九十]{1,3}|\d{1,2})", clean(text))
    return cn2int(m.group(1)) if m else None


def run_checks(D, doc_type, has_template=False):
    out = []
    add = lambda *a: out.append(Finding(*a))
    items = D.items
    by = lambda r: [it for it in items if it.role == r]
    titles = by("title")
    title = "".join(clean(t.text) for t in titles)
    tpos = titles[0].pos if titles else "开头"

    # ---------- 文种 ----------
    if not doc_type:
        add(ASK, "文种", tpos, "没有从标题里认出文种（通知、请示、报告、函、纪要等）。请告诉 Codex 是哪种文种，或在标题末尾写明文种",
            f"{TL}公文种类")
    # ---------- 标题 ----------
    if not titles:
        add(FAIL, "标题", "开头", "没有找到公文标题。标题应写在正文最前面，如「关于举办……的通知」", f"{TL}公文格式")
    else:
        ty = doc_type_of(title)
        if ty in ("请示报告", "报告请示"):
            add(FAIL, "标题文种", tpos, f"「{ty}」不是规定的文种。请示和报告是两个文种，要分开行文", f"{TL}公文种类、行文规则")
        elif not ty:
            add(FAIL, "标题文种", tpos, f"标题「{title}」末尾没有文种。标题应由发文机关名称、事由和文种组成", f"{TL}公文格式")
        elif doc_type and ty != doc_type and not (ty == "复函" and doc_type == "函"):
            add(FAIL, "标题文种", tpos, f"标题文种是「{ty}」，但指定的文种是「{doc_type}」。请确认用哪个文种", f"{TL}公文种类")
        if ty and ty not in ("请示报告", "报告请示") and "关于" not in title and doc_type != "纪要":
            add(WARN, "标题结构", tpos, f"标题「{title}」没有用「关于……的{ty}」结构。常见写法是「（发文机关）关于（事由）的{ty}」",
                "惯例（条例只规定标题由发文机关名称、事由和文种组成）")
        if re.search(r"[。！？!?；;，,]$", title):
            add(WARN, "标题标点", tpos, "标题末尾不加标点符号", "惯例")
    # ---------- 主送机关 ----------
    rec = by("recipient")
    if rec:
        r = rec[0]
        c = clean(r.text)
        if not c.endswith("："):
            add(FAIL, "主送机关冒号", r.pos, f"主送机关「{c}」最后应标全角冒号「：」", f"{GB} 7.3.2")
        names = [x for x in re.split(r"[、，,；;]", c.rstrip("：:")) if x]
        if doc_type == "请示" and len(names) > 1:
            add(FAIL, "请示只主送一个机关", r.pos,
                f"写了 {len(names)} 个主送机关（{'、'.join(names)}）。请示原则上只主送一个上级机关，其他机关需要知道的用抄送",
                f"{TL}行文规则")
        elif doc_type == "报告" and len(names) > 1:
            add(WARN, "主送机关", r.pos, f"写了 {len(names)} 个主送机关。向上级行文原则上主送一个上级机关", f"{TL}行文规则")
        if doc_type in ("请示", "报告") and any(PERSON_RE.search(n) for n in names):
            add(WARN, "主送机关", r.pos, "主送写的是领导个人。除上级机关负责人直接交办的事项外，不以本机关名义向上级机关负责人报送公文",
                f"{TL}行文规则")
    elif doc_type in ("请示", "报告", "函"):
        add(FAIL, "主送机关", "标题下", f"{doc_type}要写主送机关（标题下空一行顶格，最后加全角冒号）", f"{TL}公文格式；{GB} 7.3.2")
    elif doc_type == "通知":
        add(ASK, "主送机关", "标题下", "没有识别到主送机关。普发的通知通常写「各学院、各部门：」之类；确实不需要的可以不写", f"{TL}公文格式")

    body = [it for it in items if it.region == "main" and it.role in ("body",) and it.kind == "p"]
    tail = clean(body[-1].text) if body else ""
    tail2 = "".join(clean(b.text) for b in body[-2:])
    # ---------- 请示 ----------
    if doc_type == "请示":
        if not ASK_PHRASES.search(tail2):
            add(WARN, "请示结束语", body[-1].pos if body else "正文末尾",
                "正文末尾没有请示语。请示通常以「妥否，请批示」「以上请示，请予审批」等结尾，明确请上级答复", "惯例")
        m = re.search(r"关于(.+)的请示", title)
        multi = []
        if m and re.search(r"和|及|以及|与|并|暨|、", m.group(1)):
            multi.append(f"标题事由「{m.group(1)}」里并列了多件事")
        reqs = [it for it in items if it.region == "main" and it.kind == "p" and it.role == "body" and REQUEST_SENT.search(clean(it.text))]
        heads = {}
        cur = None
        for it in items:
            if it.region != "main":
                continue
            if it.level == 1:
                cur = it.pos
            if it in reqs:
                heads.setdefault(cur, it)
        if len(heads) >= 2:
            multi.append("正文在 " + "、".join(v.pos for v in heads.values()) + " 分别提出了不同的请求事项")
        if multi:
            add(WARN, "请示一文一事", tpos, "疑似一文多事：" + "；".join(multi) +
                "。如果确实是不相关的几件事，必须分成几份请示分别报送；如果是同一件事的几个方面，可以不改", f"{TL}行文规则")
    # ---------- 报告 ----------
    if doc_type == "报告":
        bad = [it for it in items if it.region == "main" and it.kind == "p" and REPORT_BAD.search(clean(it.text))]
        for it in bad[:3]:
            add(FAIL, "报告不得夹带请示事项", it.pos, f"「{clean(it.text)[:40]}」是请示语。报告里不能请求上级批准，需要批准的事项另写请示",
                f"{TL}行文规则")
        if not re.search(r"特此报告|专此报告|以上报告", tail2):
            add(WARN, "报告结束语", body[-1].pos if body else "正文末尾", "报告结尾通常写「特此报告」", "惯例")
    # ---------- 函 ----------
    if doc_type == "函" and not LETTER_END.search(tail2):
        add(WARN, "函的结束语", body[-1].pos if body else "正文末尾",
            "函的结尾通常有结束语：去函用「请予函复」「盼复」「特此函告」，复函用「特此函复」「此复」", "惯例")
    # ---------- 结构层次 ----------
    out += _level_checks(items)
    # ---------- 附件说明与附件 ----------
    out += _attach_checks(items)
    # ---------- 署名、成文日期 ----------
    sig, dates = by("signature"), by("date")
    if not dates and doc_type == "纪要":
        add(ASK, "成文日期", "正文末尾", "没有识别到日期。纪要一般不署名、不盖章，会议日期写在纪要标志下或正文里；如需落款日期请补上", f"{GB} 10.3")
    elif not dates:
        add(FAIL, "成文日期", "正文末尾", "没有找到成文日期。成文日期单独一行，写在署名下一行，如「2026年10月9日」", f"{TL}公文格式")
    else:
        d = dates[0]
        c = clean(d.text)
        if DATE_PLACEHOLDER.match(c) or PLACEHOLDER in c:
            pass  # 由【待填写】一项统一提示
        elif not re.fullmatch(r"\d{4}年[1-9]\d?月[1-9]\d?日", c):
            why = []
            if re.search(r"[〇○零一二三四五六七八九十Ｏ]", c):
                why.append("用了汉字数字")
            if DATE_LOOSE.match(c):
                why.append("用了「.」「-」「/」分隔")
            if re.search(r"(^|[年月])0\d", c):
                why.append("月、日前面补了 0（编了虚位）")
            if re.match(r"^\d{2}年", c):
                why.append("年份没写全称")
            if re.search(r"[０-９]", c):
                why.append("用了全角数字")
            add(FAIL, "成文日期格式", d.pos, f"「{c}」{('、'.join(why) or '写法不规范')}。应用阿拉伯数字将年、月、日标全，年份写全称，"
                f"月、日不编虚位，如「2026年10月9日」", f"{GB} 7.3.5.4")
    if not sig and doc_type != "纪要":
        add(FAIL, "发文机关署名", dates[0].pos if dates else "正文末尾",
            "没有识别到发文机关署名。署名单独一行写在成文日期上一行，用发文机关全称或规范化简称（如果已写，请确认它单独成行、紧挨着成文日期）",
            f"{TL}公文格式")
    # ---------- 版头要素 ----------
    if doc_type in ("请示", "报告") and not by("signer") and (has_template or by("doc_number")):
        add(ASK, "签发人", "版头", "上行文要在版头标注签发人姓名（发文字号居左空一字、签发人居右空一字同一行）。请确认红头模板或初稿里有「签发人：××」",
            f"{GB} 7.2.6")
    for it in by("doc_number"):
        c = clean(it.text)
        prob = []
        if not re.search(r"〔(\d{4}|【待填写】)〕", c):
            prob.append("年份要用六角括号「〔〕」括入（不是方括号或圆括号）")
        if re.search(r"第\s*\d+\s*号", c):
            prob.append("顺序号前不加「第」字")
        if re.search(r"〕0\d+号|\D0\d+号", c):
            prob.append("顺序号不编虚位（1 不写成 01）")
        if prob:
            add(FAIL, "发文字号", it.pos, f"「{c}」：" + "；".join(prob), f"{GB} 7.2.5")
    # ---------- 版记 ----------
    recs = [it for it in items if it.role in ("cc", "issuer")]
    atts = [i for i, it in enumerate(items) if it.role == "attach_head"]
    if recs and atts and items.index(recs[0]) < atts[-1]:
        add(FAIL, "版记位置", recs[0].pos, "抄送、印发写在了附件前面。附件应在版记之前，版记放在整份公文最后一页",
            f"{GB} 7.3.7、7.4")
    for it in by("cc"):
        if not clean(it.text).endswith("。"):
            add(FAIL, "抄送机关标点", it.pos, "最后一个抄送机关名称后标句号", f"{GB} 7.4.2")
    for it in by("issuer"):
        c = clean(it.text)
        m = re.search(r"(\S*年\S*月\S*日)印发$", c)
        if m and PLACEHOLDER not in m.group(1) and not re.search(r"\d{4}年[1-9]\d?月[1-9]\d?日印发$", c):
            add(FAIL, "印发日期", it.pos, "印发日期用阿拉伯数字将年、月、日标全，月、日不编虚位，后加「印发」", f"{GB} 7.4.3")
    # ---------- 待填写 ----------
    ph = [it for it in items if PLACEHOLDER in it.text]
    if ph:
        add(FAIL, "【待填写】", "、".join(it.pos for it in ph[:12]) + ("等" if len(ph) > 12 else ""),
            f"还有 {sum(it.text.count(PLACEHOLDER) for it in ph)} 处【待填写】没有填（发文字号、日期、联系人等），印发前必须补上真实信息", "")
    xx = [it for it in items if re.search(r"XX|××|xx|＊＊|\*\*", it.text)]
    if xx:
        add(WARN, "占位符", "、".join(it.pos for it in xx[:8]), "有「XX」「××」之类的占位符，请确认是否需要换成实际内容", "")
    return out


def _level_checks(items):
    """层次序数：写法不规范（⚠）、跳级（⚠，附件里不查）、同级序号不连续（✗）。正文和每个附件分别计数。"""
    out = []
    last = {lv: 0 for lv in range(1, 5)}
    top = 0          # 当前所在的最深一级（跳级判断用）
    region = None
    for it in items:
        if it.role == "attach_head" or it.region != region:
            region = it.region
            last = {lv: 0 for lv in range(1, 5)}
            top = 0
        if it.kind != "p" or not it.level or it.role != "body":
            continue
        lv = it.level
        c = clean(it.text)
        if it.bad:
            out.append(Finding(WARN, "层次序数写法", it.pos, f"「{c[:12]}…」：{it.bad}。结构层次序数依次是「一、」「（一）」「1.」「（1）」",
                               f"{GB} 7.3.3"))
        if lv > top + 1 and region == "main":
            need = {1: "一、", 2: "（一）", 3: "1.", 4: "（1）"}
            skipped = "、".join(f"「{need[k]}」" for k in range(top + 1, lv))
            out.append(Finding(WARN, "层次序数跳级", it.pos, f"「{c[:12]}…」上面没有 {skipped} 这一层。结构层次序数应依次使用",
                               f"{GB} 7.3.3"))
        n = seq_of(c, lv)
        if n is not None:
            exp = last[lv] + 1
            if n != exp:
                out.append(Finding(FAIL, "层次序数不连续", it.pos, f"「{c[:12]}…」的序号是 {n}，按顺序应为 {exp}",
                                   f"{GB} 7.3.3"))
            last[lv] = n
        for k in range(lv + 1, 5):
            last[k] = 0
        top = lv
    return out


def _norm_name(s):
    s = clean(s)
    s = re.sub(r"^附件\s*\d{0,2}\s*[:：]", "", s)
    s = re.sub(r"^\d{1,2}\s*[.．、]", "", s)
    return s.strip("《》").rstrip("。；;，,.")


def _attach_checks(items):
    out = []
    notes = [it for it in items if it.role in ("attach_note", "attach_note_cont")]
    heads = [i for i, it in enumerate(items) if it.role == "attach_head"]
    titles = []
    for i in heads:
        t = next((items[j] for j in range(i + 1, min(i + 3, len(items))) if items[j].role == "attach_title"), None)
        titles.append((items[i], t))
    names = [(_norm_name(it.text), it) for it in notes]
    for nm, it in names:
        c = clean(it.text)
        if re.search(r"[。；;，,.]$", c):
            out.append(Finding(FAIL, "附件名称标点", it.pos, f"「{c}」末尾有标点。附件名称后不加标点符号", f"{GB} 7.3.4"))
        if it.role == "attach_note" and "：" not in c[:6]:
            out.append(Finding(FAIL, "附件说明冒号", it.pos, "「附件」二字后应标全角冒号「：」", f"{GB} 7.3.4"))
    if len(names) > 1:
        unnum = [it for nm, it in names if not re.match(r"^(附件\s*[:：])?\s*\d{1,2}\s*[.．]", clean(it.text))]
        if unnum:
            out.append(Finding(FAIL, "附件顺序号", unnum[0].pos, "有多个附件时，用阿拉伯数字标注顺序号，如「附件：1.××」「2.××」",
                               f"{GB} 7.3.4"))
    if heads and not notes:
        out.append(Finding(FAIL, "附件说明", items[heads[0]].pos, f"文后附了 {len(heads)} 个附件，但正文后没有附件说明。"
                           "应在正文下空一行左空二字写「附件：附件名称」", f"{GB} 7.3.4"))
    elif notes and not heads:
        out.append(Finding(ASK, "附件与附件说明一致", notes[0].pos, f"附件说明列了 {len(names)} 个附件，但附件没有放在这份文件里。"
                           "请核对附件的标题、份数与附件说明完全一致", f"{GB} 7.3.4、7.3.7"))
    elif notes and heads:
        if len(names) != len(heads):
            out.append(Finding(FAIL, "附件与附件说明一致", notes[0].pos,
                               f"附件说明列了 {len(names)} 个附件，文后实际附了 {len(heads)} 个", f"{GB} 7.3.4"))
        for k, (h, t) in enumerate(titles):
            if k >= len(names):
                break
            real = _norm_name(t.text) if t else ""
            if t is None:
                out.append(Finding(WARN, "附件标题", h.pos, f"「{clean(h.text)}」下面没有识别到附件标题", f"{GB} 7.3.7"))
            elif real != names[k][0]:
                out.append(Finding(FAIL, "附件与附件说明一致", t.pos,
                                   f"附件说明第 {k + 1} 项是「{names[k][0]}」，实际附件标题是「{real}」，两处应完全一致", f"{GB} 7.3.4"))
            hn = re.sub(r"\D", "", clean(h.text))
            if len(heads) > 1 and hn and int(hn) != k + 1:
                out.append(Finding(FAIL, "附件顺序号", h.pos, f"第 {k + 1} 个附件标成了「{clean(h.text)}」", f"{GB} 7.3.7"))
    return out
