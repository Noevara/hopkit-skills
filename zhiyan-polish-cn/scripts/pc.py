"""改稿·中文润色：本机查错别字、标点、长句、病句、重复字词、用词不统一；能确定的自动改，出 Word 修订稿（修订模式，
在 Word / WPS 里逐条接受或拒绝）；整体润色后的稿子和原稿比一遍，也出修订稿，并列出数字有没有变。本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import copy
import datetime as dt
import itertools
import re
import sys
from collections import Counter
from difflib import SequenceMatcher
from pathlib import Path

import hk_route as hk

HAN = "一-鿿"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def q(t):
    return f"{{{W_NS}}}{t}"


TYPO = {
    "再接再励": "再接再厉", "一股作气": "一鼓作气", "迫不急待": "迫不及待", "按步就班": "按部就班", "默守成规": "墨守成规",
    "谈笑风声": "谈笑风生", "走头无路": "走投无路", "甘败下风": "甘拜下风", "自抱自弃": "自暴自弃", "穿流不息": "川流不息",
    "一愁莫展": "一筹莫展", "出奇不意": "出其不意", "美仑美奂": "美轮美奂", "暇不掩瑜": "瑕不掩瑜", "名符其实": "名副其实",
    "金榜提名": "金榜题名", "不径而走": "不胫而走", "一如继往": "一如既往", "黄梁美梦": "黄粱美梦", "既往不究": "既往不咎",
    "世外桃园": "世外桃源", "原形必露": "原形毕露", "如法泡制": "如法炮制", "声名雀起": "声名鹊起", "莫明其妙": "莫名其妙",
    "委屈求全": "委曲求全", "言简意骇": "言简意赅", "有持无恐": "有恃无恐", "根深缔固": "根深蒂固", "鞠躬尽悴": "鞠躬尽瘁",
    "迫在眉捷": "迫在眉睫", "垂手可得": "唾手可得", "记忆尤新": "记忆犹新", "发人深醒": "发人深省", "兴高彩烈": "兴高采烈",
    "心心相映": "心心相印", "一张一驰": "一张一弛", "渊远流长": "源远流长", "惮精竭虑": "殚精竭虑", "提纲携领": "提纲挈领",
    "怄心沥血": "呕心沥血", "因地治宜": "因地制宜", "相辅相承": "相辅相成", "既往开来": "继往开来", "前扑后继": "前仆后继",
    "按纳不住": "按捺不住", "披星带月": "披星戴月", "举步为艰": "举步维艰", "一诺千斤": "一诺千金", "坚苦卓绝": "艰苦卓绝",
    "励精图志": "励精图治", "人情事故": "人情世故", "大事渲染": "大肆渲染", "破斧沉舟": "破釜沉舟", "趋之若骛": "趋之若鹜",
    "不加思索": "不假思索", "直接了当": "直截了当", "再所不惜": "在所不惜", "再所难免": "在所难免", "必恭必敬": "毕恭毕敬",
    "震憾": "震撼", "部份": "部分", "即然": "既然", "必竟": "毕竟", "布署": "部署",
    "松驰": "松弛", "暴光": "曝光", "侯车": "候车", "辩别": "辨别", "分辩是非": "分辨是非", "辨论": "辩论",
    "沉缅": "沉湎", "重迭": "重叠", "坐阵": "坐镇", "编篡": "编纂", "盅惑": "蛊惑", "防碍": "妨碍",
    "搏得": "博得", "脉博": "脉搏", "宏扬": "弘扬", "气慨": "气概", "慷概": "慷慨",
    "渲泄": "宣泄", "修茸": "修葺", "九宵": "九霄", "发韧": "发轫", "峻工": "竣工", "粗旷": "粗犷", "蜇伏": "蛰伏",
    "幅射": "辐射", "膺品": "赝品", "帐号": "账号", "帐户": "账户", "帐单": "账单", "报帐": "报账", "对帐": "对账",
    "记帐": "记账", "做为": "作为",
}
MAYBE = {"按装": "安装", "既使": "即使", "秘决": "秘诀", "凑和": "凑合", "竟争": "竞争", "竟赛": "竞赛"}
TYPO_RE = re.compile("|".join(sorted(map(re.escape, TYPO), key=len, reverse=True)))
PUNCT = {",": "，", ";": "；", ":": "：", "?": "？", "!": "！"}
CJK_L = f"[{HAN}”’》）]"
CJK_R = f"[{HAN}“‘《（]"

# (名称, 正则, 替换)：能确定的才放这里，fix 会直接改
FIXES = [
    ("错别字", TYPO_RE, lambda m: TYPO[m[0]]),
    ("截止→截至", re.compile(r"截止(?:到)?(?=目前|今天|今年|本月|本年|上月|去年|年底|月底|[0-9]{1,4}年|[0-9]{1,2}月)|截至到"), "截至"),
    ("英文标点", re.compile(rf"(?<={CJK_L})\s*([,;:?!])\s*(?={CJK_R})"), lambda m: PUNCT[m[1]]),
    ("英文标点", re.compile(rf"(?<=[{HAN}])([?!])(?=\s*$)"), lambda m: PUNCT[m[1]]),
    ("英文句号", re.compile(rf"(?<=[{HAN}])\.(?=\s*$|[{HAN}])"), "。"),
    ("英文括号", re.compile(rf"\(([^()]*[{HAN}][^()]*)\)"), r"（\1）"),
    ("省略号", re.compile(rf"(?<=[{HAN}，）)」”0-9])(?:\.{{3,}}|。{{3,}}|(?<!…)…(?!…))"), "……"),
    ("破折号", re.compile(rf"(?<=[{HAN}])(?:--|—(?!—)|－－)(?=[{HAN}])"), "——"),
    ("重复标点", re.compile(r"([，。；：、])\1+"), r"\1"),
    ("全角数字字母", re.compile(r"[０-９Ａ-Ｚａ-ｚ]"), lambda m: chr(ord(m[0]) - 0xFEE0)),
    ("汉字间空格", re.compile(rf"(?<=[{HAN}，。；：！？、”’》）])[ 　]+(?=[{HAN}，。；：！？、“‘《（])"), ""),
]

REDUP = set("研究 讨论 考虑 商量 休息 活动 介绍 学习 打扫 整理 收拾 锻炼 准备 了解 检查 体验 尝试 交流 沟通 思考 总结 梳理 清理".split())
FILLER = ["进一步", "切实", "有效", "不断", "大力", "全面", "积极", "持续", "深入", "扎实", "充分", "高度"]
# (名称, 正则, 建议)：只提示，不自动改
WARNS = [
    ("可能错字", re.compile("|".join(MAYBE)), lambda m: f"可能是「{MAYBE[m[0]]}」，看上下文"),
    ("重复字", re.compile(r"的的(?!确)|(?<!不)了了(?!之)|是是(?!非)|在在|和和|把把|被被"), "多打了一个字"),
    ("重复词", re.compile(rf"([{HAN}]{{2,4}})\1"), "两个一样的词连在一起，不是有意叠用就删一个"),
    ("约数重复", re.compile(r"(大约|约|大概|近)[^，。；！？]{0,10}左右"), "「大约」和「左右」留一个"),
    ("约数重复", re.compile(r"(超过|多于|高于)[^，。；！？]{0,10}以上|(低于|少于|不足)[^，。；！？]{0,10}以下"), "「超过」和「以上」（「低于」和「以下」）留一个"),
    ("句式杂糅", re.compile(r"原因是[^。；]{0,40}(造成|引起|导致|所致)的"), "「原因是…」和「…造成的」只留一种说法"),
    ("缺主语", re.compile(r"(?:^|[。！？；])\s*(通过|经过|随着|在)[^，。；]{2,30}，(使|让)"), "「通过/经过/随着…，使…」常常没有主语，删掉「通过」或「使」"),
    ("否定不当", re.compile(r"(防止|避免|以免|切忌)[^，。；]{0,10}(不再|不要|别)"), "否定叠在一起意思反了，检查是不是要去掉「不」"),
    ("语义重复", re.compile(r"亲眼目睹|凯旋归来|凯旋而归|悬殊很大|过分溺爱|日益加剧|互相交流|共同协作|首先第一"), "意思重复了，删去多余的字"),
    ("标点", re.compile(r"，。|。，|、，|，、|！！+|？？+"), "标点重叠"),
    ("英文标点", re.compile(rf"(?<=[{HAN}])[,;:](?=\s*[A-Za-z0-9])|(?<=[A-Za-z0-9])[,;:](?=\s*[{HAN}])"), "中文句子里用中文标点"),
]


def read_paras(f, body_only=False):
    """[(段落元素或 None, 文字, 标题级别)]；docx 按阅读顺序（含表格），md/txt 每行一段"""
    if f.suffix.lower() == ".docx":
        from docx import Document
        doc = Document(str(f))
        styles = {s.style_id: s.name for s in doc.styles}
        ps = list(doc.element.body.iterchildren(q("p"))) if body_only else list(doc.element.body.iter(q("p")))
        out = []
        for p in ps:
            t = "".join(x.text or "" if x.tag == q("t") else "\t" for x in p.iter(q("t"), q("tab")) if not in_del(x))
            sid = p.find(f"{q('pPr')}/{q('pStyle')}")
            name = styles.get(sid.get(q("val")), "") if sid is not None else ""
            m = re.match(r"(?:heading|标题)\s*(\d)", name, re.I)
            out.append((p, t, int(m[1]) if m else 0))
        return doc, out
    raw = f.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = raw.decode("gb18030")
    out = []
    for line in text.splitlines():
        m = re.match(r"(#{1,6})\s+(.*)", line.strip())
        out.append((None, m[2].strip() if m else line.strip(), len(m[1]) if m else 0))
    return None, out


def in_del(x):
    for a in x.iterancestors():
        if a.tag == q("del"):
            return True
        if a.tag == q("p"):
            return False
    return False


def need_doc(path):
    f = hk.need_file(path)
    if f.suffix.lower() in (".doc", ".wps"):
        raise hk.UserError(f"{f.name} 是老格式，先在 Word / WPS 里另存为 .docx")
    if f.suffix.lower() not in (".docx", ".md", ".txt"):
        raise hk.UserError("支持 .docx、.md、.txt")
    return f


def snippet(t, a, b, pad=10):
    return ("…" if a > pad else "") + t[max(0, a - pad):a] + "【" + t[a:b] + "】" + t[b:b + pad] + ("…" if b + pad < len(t) else "")


def few_spaces_ok(rx, t):
    """一段里两处以上才当成复制带来的空格自动删；一处多半是有意隔开"""
    return len(t) >= 8 and len(rx.findall(t)) >= 2


def autofix(t):
    hits = []
    for name, rx, rep in FIXES:
        if name == "汉字间空格" and not few_spaces_ok(rx, t):
            continue
        t, k = rx.subn(rep, t)
        hits += [name] * k
    if '"' in t and re.search(f"[{HAN}]", t) and t.count('"') % 2 == 0:
        k = itertools.count()
        hits += ["英文引号"] * (t.count('"') // 2)
        t = re.sub('"', lambda m: "“" if next(k) % 2 == 0 else "”", t)
    return t, hits


def issues(t, heading=False):
    out = []
    for name, rx, rep in FIXES:
        if name == "汉字间空格" and not few_spaces_ok(rx, t):
            if len(t) >= 8 and rx.search(t):
                m = rx.search(t)
                out.append(("要看", name, m.start(), m.end(), "汉字中间有空格，不是有意隔开就删掉"))
            continue
        for m in rx.finditer(t):
            r = rep(m) if callable(rep) else m.expand(rep)
            out.append(("可自动改", name, m.start(), m.end(), f"→ {r or '（删掉）'}"))
    if '"' in t and re.search(f"[{HAN}]", t):
        i = t.index('"')
        out.append(("可自动改" if t.count('"') % 2 == 0 else "要看", "英文引号", i, i + 1, "→ 中文引号“”"))
    for name, rx, tip in WARNS:
        for m in rx.finditer(t):
            if name == "重复词" and (m[1] in REDUP or len(set(m[1])) == 1):
                continue
            a = m.start() + (len(m[0]) - len(m[0].lstrip("。！？； ")) if name == "缺主语" else 0)
            out.append(("要看", name, a, m.end(), tip(m) if callable(tip) else tip))
    for l, r in ("（）", "“”", "《》", "【】", "()"):
        if t.count(l) != t.count(r):
            i = t.find(l) if t.count(l) > t.count(r) else t.find(r)
            out.append(("要看", "成对符号", i, i + 1, f"{l}{r} 没配对（{l} {t.count(l)} 个，{r} {t.count(r)} 个）"))
    if not heading:
        pos = 0
        for s in re.split(r"(?<=[。！？!?；;])", t):
            n = len(re.sub(r"\s", "", s))
            commas = len(re.findall(r"[，,]", s))
            if n > 100:
                out.append(("要看", "长句", pos, pos + len(s), f"一句 {n} 字，拆成两三句更好读"))
            elif commas >= 7:
                out.append(("要看", "一逗到底", pos, pos + len(s), f"一句里 {commas} 个逗号，在意思转折处断开"))
            pos += len(s)
        if len(t) > 500:
            out.append(("要看", "段落太长", 0, 0, f"这一段 {len(t)} 字，可以按意思拆成两段"))
        for w in FILLER:
            if t.count(w) >= 3:
                i = t.find(w)
                out.append(("要看", "套话", i, i + len(w), f"「{w}」在这一段出现 {t.count(w)} 次，删掉几处或换成具体做法、数字"))
    return out


def cmd_check(a):
    f = need_doc(a.file)
    _, paras = read_paras(f)
    rows, n = [], 0
    eng, pct = Counter(), Counter()
    for _, t, h in paras:
        if not t.strip():
            continue
        n += 1
        for kind, name, s, e, tip in issues(t, bool(h)):
            rows.append((n, kind, name, snippet(t, s, e) if e > s else t[:30] + "…", tip))
        for w in re.findall(r"[A-Za-z][A-Za-z0-9]+", t):
            eng[w] += 1
        pct["%"] += t.count("%")
        pct["％"] += t.count("％")
    if not n:
        raise hk.UserError("没读到文字")
    groups = {}
    for w, c in eng.items():
        groups.setdefault(w.lower(), []).append((w, c))
    mixed = [g for g in groups.values() if len(g) > 1]
    tips = [f"「{'」「'.join(w for w, _ in sorted(g, key=lambda x: -x[1]))}」大小写不统一" for g in mixed]
    if pct["%"] and pct["％"]:
        tips.append(f"百分号半角 % {pct['%']} 处、全角 ％ {pct['％']} 处，统一一种")
    fixable = [r for r in rows if r[1] == "可自动改"]
    look = [r for r in rows if r[1] == "要看"]
    out = Path(a.out).expanduser() if a.out else f.parent
    out.mkdir(parents=True, exist_ok=True)
    g = hk.new_path(out / f"{f.stem}-改稿检查.md")
    lines = [f"# {f.name} 改稿检查", "", f"共 {n} 段；可以自动改 {len(fixable)} 处，要看一下 {len(look)} 处。", ""]
    for title, rs in (("可以自动改（fix 出修订稿）", fixable), ("要看一下", look)):
        if rs:
            lines += [f"## {title}", "", "| 段 | 类别 | 位置 | 建议 |", "|---|---|---|---|"]
            lines += [f"| {r[0]} | {r[2]} | {r[3].replace('|', '｜')} | {r[4]} |" for r in rs]
            lines.append("")
    if tips:
        lines += ["## 全文", ""] + [f"- {t}" for t in tips]
    g.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"{f.name}：{n} 段；可以自动改 {len(fixable)} 处，要看一下 {len(look)} 处")
    cnt = Counter(r[2] for r in rows)
    if cnt:
        print("  " + "、".join(f"{k} {v}" for k, v in cnt.most_common()))
    for r in (fixable[:8] + look[:12]):
        print(f"  第 {r[0]} 段 {r[2]}：{r[3]} {r[4]}")
    if len(rows) > 20:
        print(f"  ……其余 {len(rows) - 20} 处见报告")
    for t in tips:
        print(f"  ⚠ {t}")
    print(f"✔ {g}")
    if fixable:
        print("能自动改的用 fix 出 Word 修订稿；「要看」的是提示，不一定都错")
    return 0


# ---------- 修订稿 ----------

class Rev:
    def __init__(self, author):
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        self.E, self.qn = OxmlElement, qn
        self.author = author
        self.date = dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        self.ids = itertools.count(90001)

    def mark(self, tag):
        e = self.E(tag)
        e.set(self.qn("w:id"), str(next(self.ids)))
        e.set(self.qn("w:author"), self.author)
        e.set(self.qn("w:date"), self.date)
        return e

    def run(self, text, rpr, deleted=False):
        r = self.E("w:r")
        if rpr is not None:
            r.append(copy.deepcopy(rpr))
        for i, part in enumerate(text.split("\t")):
            if i:
                r.append(self.E("w:tab"))
            if part:
                t = self.E("w:delText" if deleted else "w:t")
                t.set(self.qn("xml:space"), "preserve")
                t.text = part
                r.append(t)
        return r

    def mark_para(self, p, tag):
        ppr = p.find(q("pPr"))
        if ppr is None:
            ppr = self.E("w:pPr")
            p.insert(0, ppr)
        rpr = ppr.find(q("rPr"))
        if rpr is None:
            rpr = self.E("w:rPr")
            tail = [x for x in ppr if x.tag in (q("sectPr"), q("pPrChange"))]
            if tail:
                tail[0].addprevious(rpr)
            else:
                ppr.append(rpr)
        rpr.append(self.mark(tag))


def para_chars(p):
    """[(字, rPr)]，段里只有普通文字时才改；有链接、图片、域、已有修订的返回 None"""
    chars, keep = [], []
    for ch in p:
        if ch.tag == q("pPr"):
            continue
        if ch.tag in (q("bookmarkStart"), q("bookmarkEnd")):
            keep.append(ch)
            continue
        if ch.tag == q("proofErr"):
            continue
        if ch.tag != q("r"):
            return None, None
        rpr = ch.find(q("rPr"))
        for x in ch:
            if x.tag in (q("rPr"), q("lastRenderedPageBreak")):
                continue
            if x.tag == q("t"):
                chars += [(c, rpr) for c in (x.text or "")]
            elif x.tag == q("tab"):
                chars.append(("\t", rpr))
            else:
                return None, None
    return chars, keep


def merge_ops(ops):
    ops = [list(o) for o in ops]
    changed = True
    while changed:
        changed = False
        for k in range(1, len(ops) - 1):
            if ops[k][0] == "equal" and ops[k][2] - ops[k][1] <= 1 and ops[k - 1][0] != "equal" and ops[k + 1][0] != "equal":
                ops[k - 1:k + 2] = [["replace", ops[k - 1][1], ops[k + 1][2], ops[k - 1][3], ops[k + 1][4]]]
                changed = True
                break
    return ops


def groups(chars, i1, i2):
    out = []
    for c, r in chars[i1:i2]:
        if out and out[-1][1] is r:
            out[-1][0] += c
        else:
            out.append([c, r])
    return out


def texts(p):
    acc = rej = ""
    for x in p.iter(q("t"), q("delText"), q("tab")):
        anc = {a.tag for a in x.iterancestors() if a.tag in (q("ins"), q("del"))}
        c = "\t" if x.tag == q("tab") else (x.text or "")
        if q("del") not in anc:
            acc += c
        if q("ins") not in anc:
            rej += c
    return acc, rej


def rewrite(R, p, new):
    chars, keep = para_chars(p)
    if chars is None:
        return False
    old = "".join(c for c, _ in chars)
    ops = merge_ops(SequenceMatcher(None, old, new, autojunk=False).get_opcodes())
    for ch in list(p):
        if ch.tag != q("pPr"):
            p.remove(ch)
    for e in keep:
        if e.tag == q("bookmarkStart"):
            p.append(e)
    for tag, i1, i2, j1, j2 in ops:
        if tag == "equal":
            for t, r in groups(chars, i1, i2):
                p.append(R.run(t, r))
            continue
        if i2 > i1:
            d = R.mark("w:del")
            for t, r in groups(chars, i1, i2):
                d.append(R.run(t, r, True))
            p.append(d)
        if j2 > j1:
            rpr = chars[i1][1] if i1 < len(chars) else (chars[-1][1] if chars else None)
            if tag == "insert" and i1 > 0:
                rpr = chars[i1 - 1][1]
            e = R.mark("w:ins")
            e.append(R.run(new[j1:j2], rpr))
            p.append(e)
    for e in keep:
        if e.tag == q("bookmarkEnd"):
            p.append(e)
    acc, rej = texts(p)
    if acc != new or rej != old:
        raise hk.UserError("生成修订时文字没对上（程序问题），这一稿先手动改")
    return True


def delete_para(R, p):
    chars, keep = para_chars(p)
    if chars is None:
        return False
    for ch in list(p):
        if ch.tag != q("pPr"):
            p.remove(ch)
    d = R.mark("w:del")
    for t, r in groups(chars, 0, len(chars)):
        d.append(R.run(t, r, True))
    p.append(d)
    R.mark_para(p, "w:del")
    return True


def insert_para(R, anchor, before, template, text):
    p = R.E("w:p")
    if template is not None:
        ppr = template.find(q("pPr"))
        if ppr is not None:
            ppr = copy.deepcopy(ppr)
            for x in ppr.findall(q("sectPr")) + ppr.findall(q("rPr")):
                ppr.remove(x)
            p.append(ppr)
    R.mark_para(p, "w:ins")
    rpr = template.find(f"{q('r')}/{q('rPr')}") if template is not None else None
    e = R.mark("w:ins")
    e.append(R.run(text, rpr))
    p.append(e)
    if before:
        anchor.addprevious(p)
    else:
        anchor.addnext(p)
    return p


def to_docx(f, paras):
    from docx import Document
    doc = Document()
    out = []
    for _, t, h in paras:
        if not t:
            continue
        if h:
            par = doc.add_heading(clean_new(t), min(h, 4))
        else:
            m = re.match(r"([-*+]|\d{1,3}[.)])\s+(.*)", t)
            par = doc.add_paragraph(style=("List Number" if m[1][0].isdigit() else "List Bullet") if m else None)
            for k, seg in enumerate(re.split(r"\*\*(.+?)\*\*", m[2] if m else t)):
                if seg:
                    par.add_run(seg).bold = k % 2 == 1 or None
        out.append((par._p, par.text, h))
    return doc, out


def save_doc(doc, f, out, tag):
    o = Path(out).expanduser() if out else f.parent
    o.mkdir(parents=True, exist_ok=True)
    g = hk.new_path(o / f"{f.stem}_{tag}.docx")
    doc.save(str(g))
    return g


def cmd_fix(a):
    f = need_doc(a.file)
    doc, paras = read_paras(f)
    if doc is None:
        doc, paras = to_docx(f, paras)
    R = Rev(a.author)
    n, done, skip, cnt, shown = 0, 0, [], Counter(), []
    for p, t, h in paras:
        if not t.strip():
            continue
        n += 1
        new, hits = autofix(t)
        if new == t:
            continue
        if rewrite(R, p, new):
            done += 1
            cnt.update(hits)
            if len(shown) < 12:
                ops = [o for o in merge_ops(SequenceMatcher(None, t, new, autojunk=False).get_opcodes()) if o[0] != "equal"]
                shown.append(f"  第 {n} 段：" + "；".join(f"{t[o[1]:o[2]] or '（无）'}→{new[o[3]:o[4]] or '（删）'}".replace("\t", "⇥") for o in ops[:4]))
        else:
            skip.append(n)
    if not done:
        print(f"{f.name}：没有能自动改的地方" + (f"（第 {'、'.join(map(str, skip[:10]))} 段有链接、图片或域，没动，自己看）" if skip else ""))
        return 0
    g = save_doc(doc, f, a.out, "修订")
    print(f"{f.name}：{n} 段里改了 {done} 段（" + "、".join(f"{k} {v}" for k, v in cnt.most_common()) + "）")
    print("\n".join(shown))
    if skip:
        print(f"  ⚠ 第 {'、'.join(map(str, skip[:10]))} 段有链接、图片、域或已有修订，没动，按 check 报告手动改")
    print(f"✔ {g}（修订模式：Word「审阅」→ 接受 / 拒绝；WPS「审阅」→ 接受 / 拒绝）")
    print("「要看」的问题（长句、病句、重复词）不自动改，用 check 看报告")
    return 0


def sim(x, y):
    m = SequenceMatcher(None, x, y, autojunk=False)
    if m.real_quick_ratio() < 0.3 or m.quick_ratio() < 0.3:
        return 0.0
    return m.ratio()


def dp_align(A, B, oa, ob):
    if len(A) * len(B) > 150000:
        out = [(oa + i, ob + i) for i in range(min(len(A), len(B)))]
        out += [(oa + i, None) for i in range(len(B), len(A))] + [(None, ob + j) for j in range(len(A), len(B))]
        return out
    m, n = len(A), len(B)
    S = [[0.0] * (n + 1) for _ in range(m + 1)]
    sm = {}
    for i in range(1, m + 1):
        for j in range(1, n + 1):
            s = sim(A[i - 1], B[j - 1])
            sm[i, j] = s
            S[i][j] = max(S[i - 1][j], S[i][j - 1], S[i - 1][j - 1] + s if s >= 0.35 else -1)
    out, i, j = [], m, n
    while i or j:
        if i and j and sm[i, j] >= 0.35 and S[i][j] == S[i - 1][j - 1] + sm[i, j]:
            out.append((oa + i - 1, ob + j - 1))
            i, j = i - 1, j - 1
        elif i and (not j or S[i][j] == S[i - 1][j]):
            out.append((oa + i - 1, None))
            i -= 1
        else:
            out.append((None, ob + j - 1))
            j -= 1
    return out[::-1]


def align(A, B):
    res = []
    for tag, i1, i2, j1, j2 in SequenceMatcher(None, A, B, autojunk=False).get_opcodes():
        if tag == "equal":
            res += [(i1 + k, j1 + k) for k in range(i2 - i1)]
        else:
            res += dp_align(A[i1:i2], B[j1:j2], i1, j1)
    return res


NUM = re.compile(r"\d+(?:[.,]\d+)*%?")


def clean_new(t):
    t = re.sub(r"^(#{1,6}|[-*+])\s+", "", t.strip())
    return re.sub(r"\*\*(.+?)\*\*", r"\1", t)


def cmd_revise(a):
    f = need_doc(a.file)
    g = need_doc(a.new)
    doc, paras = read_paras(f, body_only=True)
    if doc is None:
        doc, paras = to_docx(f, paras)
    old = [(p, t, h) for p, t, h in paras if t.strip()]
    _, newp = read_paras(g, body_only=True)
    newp = [(clean_new(t), h) for _, t, h in newp if t.strip()]
    new = [t for t, _ in newp]
    if not old or not new:
        raise hk.UserError("原稿或改后的稿子是空的")
    A = [t for _, t, _ in old]
    pairs = align(A, new)
    R = Rev(a.author)
    changed, ins, dels, skip, big = 0, 0, 0, [], []
    anchor = None
    for x, (i, j) in enumerate(pairs):
        if i is not None:
            p = old[i][0]
            if j is None:
                if delete_para(R, p):
                    dels += 1
                else:
                    skip.append(i + 1)
            elif A[i] != new[j]:
                r = SequenceMatcher(None, A[i], new[j], autojunk=False).ratio()
                if rewrite(R, p, new[j]):
                    changed += 1
                    if r < 0.5:
                        big.append(i + 1)
                else:
                    skip.append(i + 1)
            anchor = p
        else:
            nxt = next((old[k][0] for k, _ in pairs[x:] if k is not None), None)
            lv = newp[j][1]
            if lv:
                tpl = next((p for p, _, h in old if h == lv), None) or next((p for p, _, h in old if h), None)
            else:
                tpl = anchor if anchor is not None and not re.match(r"(?:heading|标题)", style_name(doc, anchor), re.I) else (nxt if nxt is not None else anchor)
            if anchor is None:
                anchor = insert_para(R, nxt, True, tpl, new[j])
            else:
                anchor = insert_para(R, anchor, False, tpl, new[j])
            ins += 1
    if not (changed or ins or dels):
        print("两稿文字一样，没有要修订的地方")
        return 0
    out = save_doc(doc, f, a.out, "润色修订")
    total_old = sum(len(t) for t in A)
    ratio = 1 - SequenceMatcher(None, "\n".join(A), "\n".join(new), autojunk=False).ratio() if total_old < 60000 else None
    print(f"原稿 {len(A)} 段 → 改后 {len(new)} 段：改了 {changed} 段，新加 {ins} 段，删了 {dels} 段" + (f"；整体改动约 {ratio:.0%}" if ratio is not None else ""))
    if big:
        print(f"  ⚠ 第 {'、'.join(map(str, big[:10]))} 段改动超过一半，核对意思有没有变")
    if skip:
        print(f"  ⚠ 第 {'、'.join(map(str, skip[:10]))} 段有链接、图片、域或已有修订，没动，手动改")
    no, nn = Counter(NUM.findall("\n".join(A))), Counter(NUM.findall("\n".join(new)))
    add, lost = nn - no, no - nn
    if add:
        print(f"  ⚠ 改后多出来的数字：{'、'.join(list(add.elements())[:12])}（原稿没有，核对是不是编的）")
    if lost:
        print(f"  ⚠ 原稿有、改后没了的数字：{'、'.join(list(lost.elements())[:12])}")
    if not add and not lost:
        print("  ✔ 数字前后一致")
    print(f"✔ {out}（修订模式：在 Word / WPS「审阅」里逐条接受或拒绝）")
    return 0


def style_name(doc, p):
    sid = p.find(f"{q('pPr')}/{q('pStyle')}")
    if sid is None:
        return ""
    for s in doc.styles:
        if s.style_id == sid.get(q("val")):
            return s.name
    return ""


def cmd_text(a):
    f = need_doc(a.file)
    _, paras = read_paras(f, body_only=True)
    lines = [("#" * h + " " if h else "") + t for _, t, h in paras if t.strip()]
    if not lines:
        raise hk.UserError("没读到文字")
    o = Path(a.out).expanduser() if a.out else f.parent
    o.mkdir(parents=True, exist_ok=True)
    g = hk.new_path(o / f"{f.stem}-正文.md")
    g.write_text("\n\n".join(lines) + "\n", encoding="utf-8")
    words = sum(len(re.sub(r"\s", "", x)) for x in lines)
    print(f"✔ {g}：{len(lines)} 段，约 {words:,} 字（只有正文段落，表格、页眉页脚、脚注不在里面）")
    print("复制一份改，段落顺序和分段尽量不变，改完用 revise 出修订稿")
    return 0


def doctor():
    import platform
    import docx  # noqa: F401
    print(f"Python {platform.python_version()}（{platform.system()}）；Word 组件：有")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="pc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("check", help="查错别字、标点、长句、病句")
    c.add_argument("file")
    c.add_argument("--out")
    c = s.add_parser("fix", help="能确定的自动改，出 Word 修订稿")
    c.add_argument("file")
    c.add_argument("--out")
    c.add_argument("--author", default="改稿")
    c = s.add_parser("text", help="导出正文（md），用来润色")
    c.add_argument("file")
    c.add_argument("--out")
    c = s.add_parser("revise", help="原稿和润色稿比对，出 Word 修订稿")
    c.add_argument("file", help="原稿")
    c.add_argument("new", help="改后的稿子（md / txt / docx）")
    c.add_argument("--out")
    c.add_argument("--author", default="润色")
    return hk.run(p, {"check": cmd_check, "fix": cmd_fix, "text": cmd_text, "revise": cmd_revise}, argv)


if __name__ == "__main__":
    sys.exit(main())
