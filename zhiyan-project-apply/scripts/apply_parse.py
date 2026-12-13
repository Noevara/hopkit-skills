"""课题申报书：读 Markdown / Word，拆出各部分、进度、经费、成员、参考文献，做核对。"""
from __future__ import annotations

import datetime as dt
import re

import hk_route as hk

ALIAS = [
    ("选题依据", ("问题的提出", "问题提出", "选题依据", "选题背景", "研究背景", "选题缘由", "立项依据", "研究缘起")),
    ("概念界定", ("核心概念界定", "核心概念", "概念界定", "相关概念界定")),
    ("研究现状", ("国内外研究现状述评", "国内外研究现状", "研究现状述评", "研究现状", "文献综述", "学术史梳理", "研究动态")),
    ("研究价值", ("研究价值", "研究意义", "选题意义", "理论意义", "实践意义", "应用价值")),
    ("研究目标", ("研究目标", "研究目的", "主要目标")),
    ("研究内容", ("研究内容", "主要内容", "研究的主要内容")),
    ("研究假设", ("研究假设", "研究假说")),
    ("重点难点", ("研究重点难点", "重点难点", "研究重点", "研究难点", "拟解决的关键问题", "关键问题")),
    ("思路方法", ("研究思路与方法", "研究思路和方法", "思路方法", "研究思路", "研究方法", "技术路线", "研究设计", "实施步骤")),
    ("创新之处", ("创新之处", "研究创新", "特色与创新", "创新点")),
    ("预期成果", ("预期研究成果", "预期成果", "成果形式", "最终成果")),
    ("研究进度", ("研究进度安排", "研究进度", "进度安排", "研究计划", "实施计划", "时间安排", "研究步骤")),
    ("研究基础", ("前期研究基础", "研究基础", "前期成果", "前期相关研究成果", "已有基础", "完成课题的保障条件", "保障条件", "条件保障")),
    ("经费预算", ("经费预算", "经费概算", "预算", "经费安排")),
    ("课题组成员", ("课题组成员", "课题组主要成员", "主要参加者", "研究团队", "成员及分工", "人员分工")),
    ("参考文献", ("参考文献", "主要参考文献")),
]
NEED = ["选题依据", "研究现状", "研究目标", "研究内容", "思路方法", "研究进度", "预期成果"]
META = ("类别", "课题类别", "学科", "学科分类", "申请人", "负责人", "主持人", "单位", "工作单位", "所在单位", "起止", "起止时间",
        "研究期限", "申请经费", "经费", "字数限制", "字数", "活页", "成员上限", "参考文献要求", "职称")
CN = "一二三四五六七八九十"


def norm_section(h):
    h = re.sub(rf"^(?:[{CN}]+\s*[、.．]|[（(][{CN}\d]+[)）]|\d+(?:\.\d+)*\s*[、.．]?)\s*", "", h.strip()).strip("：: ")
    for key, names in ALIAS:
        if h in names:
            return key, h
    for key, names in ALIAS:
        if any(n in h for n in names):
            return key, h
    return None, h


def normalize(text):
    if re.search(r"^\s*##\s", text, re.M):
        return text
    out = []
    for raw in text.splitlines():
        t = raw.strip()
        m = re.match(rf"^(?:[{CN}]+\s*[、.．]|第[{CN}]+部分\s*)\s*(\S.{{1,24}})$", t)
        if m and not re.search(r"[。；]$", t) and norm_section(m[1])[0]:
            out.append("## " + m[1])
            continue
        b = t.strip("：: ")
        if any(b in names for _, names in ALIAS):
            out.append("## " + b)
            continue
        if t.startswith("|") and t.endswith("|"):
            cs = [c.strip() for c in t.strip("|").split("|")]
            done = False
            for i in range(0, len(cs) - 1, 2):
                k = re.sub(r"\s", "", cs[i])
                if k in META or k in ("课题名称", "题目"):
                    out.append(f"{k}：{cs[i + 1]}")
                    done = True
            if done:
                continue
        out.append(raw)
    return "\n".join(out)


class Doc:
    def __init__(self):
        self.title = ""
        self.meta = {}
        self.sections = []

    def sec(self, key):
        for k, n, lines in self.sections:
            if k == key:
                return lines
        return None

    def text(self, key):
        lines = self.sec(key)
        return "\n".join(lines).strip() if lines else ""

    def m(self, *keys):
        for k in keys:
            if self.meta.get(k):
                return self.meta[k]
        return ""


def parse(text):
    text = normalize(text)
    d = Doc()
    cur = None
    for raw in text.splitlines():
        t = raw.strip()
        if not t:
            if cur and cur[2] and cur[2][-1]:
                cur[2].append("")
            continue
        m = re.match(r"^#\s+(.*)$", t)
        if m and not d.title:
            d.title = re.sub(r"^(课题名称|题目)\s*[：:]\s*", "", m[1]).strip()
            continue
        m = re.match(r"^##\s+(.*)$", t)
        if m:
            k, _ = norm_section(m[1])
            cur = (k, m[1].strip(), [])
            d.sections.append(cur)
            continue
        if cur is None:
            mm = re.match(r"^[-*•]?\s*([^：:\s]{2,6})\s*[：:]\s*(.*)$", t)
            if mm and mm[1] in ("课题名称", "题目"):
                d.title = mm[2].strip()
                continue
            if mm and mm[1] in META:
                d.meta[mm[1]] = mm[2].strip()
                continue
            if not d.title:
                d.title = t
            continue
        cur[2].append(t)
    for _, _, lines in d.sections:
        while lines and not lines[-1]:
            lines.pop()
    if not d.sections:
        raise hk.UserError("没读到内容：用「## 选题依据」「## 研究内容」这样的二级标题分段（Word 里写「一、选题依据」也行）")
    return d


def wc(text):
    """按 Word 的算法数字数：汉字和中文标点各算 1，英文单词、数字串算 1"""
    t = re.sub(r"^#+\s*", "", text, flags=re.M)
    cjk = len(re.findall(r"[一-鿿㐀-䶿]", t))
    punct = len(re.findall(r"[，。、；：？！“”‘’（）《》【】—…·「」『』]", t))
    words = len(re.findall(r"[A-Za-z]+(?:['’-][A-Za-z]+)*|\d+(?:[.,]\d+)*", t))
    return cjk + punct + words


BODY_SKIP = {"经费预算", "课题组成员", "参考文献", "研究基础"}


def body_wc(d, skip=BODY_SKIP):
    return sum(wc("\n".join(lines)) for k, _, lines in d.sections if k not in skip)


# ---------- 日期 ----------

def pmonth(s):
    s = s.strip()
    m = re.match(r"^(\d{4})\s*[-./年]\s*(\d{1,2})(?:\s*[-./月]\s*(\d{1,2})\s*日?)?\s*月?$", s)
    if m:
        mo = int(m[2])
        if 1 <= mo <= 12:
            return dt.date(int(m[1]), mo, int(m[3]) if m[3] and 1 <= int(m[3]) <= 31 else 1)
    m = re.match(r"^(\d{4})\s*年?$", s)
    if m:
        return dt.date(int(m[1]), 1, 1)
    return None


DATE = r"\d{4}\s*[-./年]\s*\d{1,2}(?:\s*[-./月]\s*\d{1,2}\s*日?)?\s*月?"
RANGE_RE = re.compile(rf"({DATE})\s*(?:~|～|—|–|-|－|至|到)+\s*({DATE}|\d{{1,2}}\s*月)")


def month_end(d):
    nx = dt.date(d.year + (d.month == 12), d.month % 12 + 1, 1)
    return nx - dt.timedelta(days=1)


def prange(line):
    m = RANGE_RE.search(line)
    if not m:
        return None
    a = pmonth(m[1])
    bs = m[2]
    if re.fullmatch(r"\d{1,2}\s*月", bs) and a:
        b = dt.date(a.year, int(re.match(r"\d+", bs)[0]), 1)
    else:
        b = pmonth(bs)
    if not a or not b:
        return None
    end = b if re.search(r"\d{1,2}\s*日|[-./]\d{1,2}[-./]\d{1,2}", m[2]) else month_end(b)
    rest = (line[:m.start()] + line[m.end():]).strip(" ：:，,—-|")
    return a, end, rest


def period(d):
    v = d.m("起止", "起止时间", "研究期限")
    r = prange(v) if v else None
    return (r[0], r[1]) if r else None


def phases(d):
    out = []
    for ln in d.sec("研究进度") or []:
        r = prange(ln)
        if r:
            out.append(r)
    return out


# ---------- 经费 ----------

MONEY = re.compile(r"(\d+(?:\.\d+)?)\s*(万元|万|千元|元)?")


def pmoney(s, default_unit="元"):
    m = MONEY.search(s.replace(",", "").replace("，", ""))
    if not m:
        return None
    v = float(m[1])
    unit = m[2] or default_unit
    return v * (10000 if unit.startswith("万") else 1000 if unit == "千元" else 1)


def budget(d):
    rows = []
    unit = "万元" if re.search(r"单位\s*[：:]\s*万元|（万元）|\(万元\)", d.text("经费预算")) else "元"
    for ln in d.sec("经费预算") or []:
        s = re.sub(r"^[-*•\d.、\s]+(?=[^\d])", "", ln)
        if s.startswith("|"):
            cs = [c.strip() for c in s.strip("|").split("|")]
            if not cs or re.fullmatch(r"[-:\s]*", "".join(cs)) or not re.search(r"\d", "".join(cs[1:])):
                continue
            name, amt, note = cs[0], cs[1], "；".join(c for c in cs[2:] if c)
        else:
            m = re.match(r"^([^\d：:|]{2,16}?)\s*[：:]?\s*(\d[\d.,，]*\s*(?:万元|万|千元|元)?)\s*[，,；;（(]?\s*(.*?)[)）]?$", s)
            if not m:
                continue
            name, amt, note = m[1], m[2], m[3]
        name = name.strip(" ：:")
        if re.search(r"合计|总计|小计|共计", name):
            continue
        v = pmoney(amt, unit)
        if v is None:
            continue
        rows.append((name, v, note.strip()))
    return rows


def members(d):
    out = []
    for ln in d.sec("课题组成员") or []:
        s = re.sub(r"^[-*•\d.、\s]+", "", ln)
        if s.startswith("|"):
            cs = [c.strip() for c in s.strip("|").split("|")]
            if re.fullmatch(r"[-:\s]*", "".join(cs)) or cs[0] in ("姓名", "成员"):
                continue
        else:
            sep = r"\s*[|｜]\s*" if re.search(r"[|｜]", s) else r"\s*[\t，,、]\s*|\s{2,}|\s+(?=\S*(?:教授|讲师|教师|高级|一级|二级|三级|研究员|主任|校长|博士|硕士))"
            cs = [c.strip() for c in re.split(sep, s, maxsplit=2) if c.strip()]
        if cs and 2 <= len(cs[0]) <= 8:
            out.append(cs)
    return out


def refs(d):
    out = []
    for ln in d.sec("参考文献") or []:
        s = re.sub(r"^\s*(?:\[\d+\]|［\d+］|\d+[.、]|[-*•])\s*", "", ln)
        if len(s) > 8:
            out.append(s)
    return out


# ---------- 核对 ----------

ANON = ("本人", "笔者所在", "我校", "本校", "我院", "本院", "我单位", "本单位", "我园", "本园", "我区", "我所在")
WEAK_TITLE = ("浅谈", "浅析", "初探", "刍议", "之我见", "小议", "试论")


def sub_keys(d):
    """小标题里写到的部分（社科活页把学术史梳理、主要目标写在「（二）」这种小标题里）"""
    out = set()
    for _, _, lines in d.sections:
        for ln in lines:
            t = ln.strip()
            if len(t) <= 40 and not re.search(r"[。；]$", t) and re.match(rf"^(?:#{{3,6}}\s*|[（(][{CN}\d]+[)）]|\d+[.、．])", t):
                k, _ = norm_section(re.sub(r"^#+\s*", "", t))
                if k:
                    out.add(k)
    return out


def check(d, limit=None, caps=None, today=None):
    out = []
    today = today or dt.date.today()
    t = d.title
    if not t:
        out.append(("✘", "没写课题名称", "第一行写「# 课题名称」"))
    else:
        n = len(re.sub(r"\s", "", t))
        if n > 40:
            out.append(("✘", f"题目 {n} 个字", "多数课题要求不超过 40 字（含标点），压到 30 字左右"))
        elif n > 30:
            out.append(("提醒", f"题目 {n} 个字", "偏长，看当年通知的字数要求"))
        if any(w in t for w in WEAK_TITLE):
            out.append(("提醒", "题目用了论文口气（浅谈、初探、试论）", "课题题目写清研究对象、问题和方法，如「……的实践研究」"))
        if re.search(r"[？?！!]", t):
            out.append(("提醒", "题目里有问号、感叹号", "课题题目一般用陈述句"))
        if "研究研究" in t or t.count("研究") > 2:
            out.append(("提醒", "题目里「研究」重复了", ""))
    has = {k for k, _, _ in d.sections} | sub_keys(d)
    for k in NEED:
        if k not in has:
            out.append(("✘", f"少了「{k}」", ""))
    if "概念界定" not in has:
        out.append(("提醒", "没写核心概念界定", "教育类、社科类课题多半要求界定题目里的关键词"))
    if "研究现状" in has:
        rs = d.text("研究现状")
        if not re.search(r"\[\d+\]|［\d+］|（[^）]{1,20}[,，]\s*\d{4}）|\([^)]{1,30},\s*\d{4}\)|\d{4}\s*年", rs):
            out.append(("提醒", "研究现状里没引文献", "述评要写清谁、哪年、做了什么，再说不足"))
        if not re.search(r"不足|空白|局限|缺乏|较少|尚未|有待|欠缺|忽视|不够", rs):
            out.append(("提醒", "研究现状只「述」没「评」", "最后写清已有研究的不足，引出本课题要做什么"))
    goals = [x for x in (d.sec("研究目标") or []) if x.strip()]
    if len(goals) > 6:
        out.append(("提醒", f"研究目标写了 {len(goals)} 条", "目标 2–4 条为宜，太多显得做不完"))
    meth = d.text("思路方法")
    if meth and wc(meth) < 120:
        out.append(("提醒", f"思路方法只有 {wc(meth)} 字", "方法不只列名称，要写清对谁、怎么做、用什么工具（问卷、访谈提纲、样本量）"))
    total = body_wc(d)
    lim = limit or pmoney(d.m("字数限制", "字数") or "", "元")
    if lim:
        lim = int(lim)
        if total > lim:
            out.append(("✘", f"正文（不算参考文献、成员、经费、研究基础）约 {total} 字，超过限制 {lim} 字", f"删掉约 {total - lim} 字"))
        elif total < lim * 0.6:
            out.append(("提醒", f"正文约 {total} 字，限制 {lim} 字", "写得偏少，论证可能不够充分"))
    if re.search(r"是|true|yes|匿名", d.m("活页"), re.I):
        names = [x for x in (d.m("申请人", "负责人", "主持人"), d.m("单位", "工作单位", "所在单位")) if x]
        names += [m[0] for m in members(d)]
        body = "\n".join(ln for k, _, lines in d.sections if k != "课题组成员" for ln in lines)
        hit = sorted({n for n in names if len(n) >= 2 and n in body})
        if hit:
            out.append(("✘", f"活页里出现了 {'、'.join(hit[:5])}", "活页要匿名，不能出现申请人、成员姓名和单位"))
        an = sorted({w for w in ANON if w in body})
        if an:
            out.append(("✘", f"活页里有「{'」「'.join(an)}」", "会暴露身份，改成「研究者」「实验学校」「本课题组」"))
        if "课题组成员" in has:
            out.append(("提醒", "活页里有「课题组成员」", "成员信息填在申请书的表格里，活页不放"))
    per = period(d)
    ph = phases(d)
    if "研究进度" in has and not ph:
        out.append(("提醒", "进度没写日期", "一行一个阶段：「2027-03 ~ 2027-08 准备阶段：……」"))
    if ph:
        for i in range(1, len(ph)):
            a, b = ph[i - 1], ph[i]
            if b[0] < a[0]:
                out.append(("✘", f"进度顺序乱了：「{b[2][:12]}」{b[0]:%Y-%m} 在「{a[2][:12]}」{a[0]:%Y-%m} 前面", ""))
            elif (b[0] - a[1]).days > 31:
                out.append(("提醒", f"「{a[2][:12]}」{a[1]:%Y-%m} 和「{b[2][:12]}」{b[0]:%Y-%m} 之间空了几个月", ""))
        for a, b, name in ph:
            if b < a:
                out.append(("✘", f"「{name[:12]}」结束 {b:%Y-%m} 早于开始 {a:%Y-%m}", ""))
        if per:
            s, e = per
            if ph[0][0] < s or max(x[1] for x in ph) > e:
                out.append(("✘", f"进度 {ph[0][0]:%Y-%m} ~ {max(x[1] for x in ph):%Y-%m} 超出了研究期限 {s:%Y-%m} ~ {e:%Y-%m}", ""))
            elif (e - max(x[1] for x in ph)).days > 62:
                out.append(("提醒", f"进度到 {max(x[1] for x in ph):%Y-%m} 就结束了，期限到 {e:%Y-%m}", ""))
        if not re.search(r"结题|总结|鉴定|验收", ph[-1][2]):
            out.append(("提醒", "最后一个阶段没写结题、总结", ""))
        if ph[0][0] < today.replace(day=1) - dt.timedelta(days=62):
            out.append(("提醒", f"进度从 {ph[0][0]:%Y-%m} 开始，已经过去了", "按立项时间往后排"))
    if per:
        months = (per[1].year - per[0].year) * 12 + per[1].month - per[0].month + 1
        if months > 36:
            out.append(("提醒", f"研究期限 {months} 个月", "一般课题 1–3 年，看通知要求"))
        for ln in d.sec("预期成果") or []:
            for m in re.finditer(DATE, ln):
                x = pmonth(m[0])
                if x and not (per[0] <= x <= per[1]):
                    out.append(("✘", f"预期成果里的 {x:%Y-%m}（「{ln.strip()[:14]}」）不在研究期限里", ""))
    ach = d.text("预期成果")
    if ach and not re.search(r"报告|论文|著作|专著|案例|课例|资源|手册|集|软件|专利|咨询|建议", ach):
        out.append(("提醒", "预期成果没写成果形式", "写清研究报告、论文（几篇）、案例集等"))
    if re.search(r"核心期刊|CSSCI|北大核心|SCI", ach) and not re.search(r"拟|力争|争取", ach):
        out.append(("提醒", "预期成果承诺了核心期刊", "写「拟在……发表」，结题时要按承诺验收"))
    rows = budget(d)
    if "经费预算" in has and not rows:
        out.append(("提醒", "经费预算没读到金额", "一行一项：「资料费 3000 元 用途」"))
    if rows:
        tot = sum(v for _, v, _ in rows)
        ask = pmoney(d.m("申请经费", "经费") or "", "万元") if d.m("申请经费", "经费") else None
        if ask and abs(tot - ask) > 0.5:
            out.append(("✘", f"各项加起来 {tot:,.0f} 元，申请经费 {ask:,.0f} 元", "对不上，改一边"))
        nonote = [n for n, v, note in rows if not note]
        if nonote:
            out.append(("提醒", f"这几项没写用途：{'、'.join(nonote[:5])}", "每项写清算法，如「问卷印刷 500 份 × 4 元」"))
        for n, v, _ in rows:
            sh = v / tot * 100 if tot else 0
            for k, cap in (caps or {}).items():
                if k in n and sh > cap + 0.01:
                    out.append(("✘", f"「{n}」{v:,.0f} 元，占 {sh:.1f}%，超过上限 {cap:g}%", ""))
            if not caps and re.search(r"设备", n) and sh > 30:
                out.append(("提醒", f"「{n}」占 {sh:.0f}%", "教育、社科课题设备费占比高容易被砍，看通知有没有上限"))
            if re.search(r"招待|餐|礼品|烟酒|罚款", n):
                out.append(("✘", f"「{n}」一般不能列支", ""))
        dup = {n for n, _, _ in rows if [x[0] for x in rows].count(n) > 1}
        if dup:
            out.append(("提醒", f"重复的科目：{'、'.join(dup)}", ""))
    mem = members(d)
    cap = d.m("成员上限")
    if cap and mem and re.search(r"\d+", cap) and len(mem) > int(re.search(r"\d+", cap)[0]):
        out.append(("✘", f"成员 {len(mem)} 人，超过上限 {cap}", ""))
    nofen = [m[0] for m in mem if len(m) < 2 or not any(re.search(r"负责|撰写|调研|实验|统计|分析|设计|实施|收集|整理|研究|执笔|协调|组织", c) for c in m[1:])]
    if mem and nofen and len(nofen) * 2 >= len(mem):
        out.append(("提醒", f"这几个成员没写分工：{'、'.join(nofen[:5])}", "每人写清负责哪一块"))
    rf = refs(d)
    if "参考文献" in has or rf:
        if len(rf) < 10:
            out.append(("提醒", f"参考文献 {len(rf)} 条", "一般列 15–30 条，看通知要求"))
        yrs = [int(y) for r in rf for y in re.findall(r"(?:^|[^\d])((?:19|20)\d{2})(?:[^\d]|$)", r)[:1]]
        if yrs:
            recent = sum(1 for y in yrs if y >= today.year - 5)
            if recent < len(yrs) * 0.3:
                out.append(("提醒", f"近 5 年的文献只有 {recent} 条（共 {len(yrs)} 条有年份）", "补近几年的研究，说明你了解最新进展"))
            fut = [y for y in yrs if y > today.year]
            if fut:
                out.append(("✘", f"参考文献里有 {fut[0]} 年的", "年份写错了"))
        notype = [r for r in rf if not re.search(r"\[(?:J|M|D|C|N|R|S|P|EB/OL|Z|G|A)\]", r)]
        if rf and len(notype) > len(rf) / 2:
            out.append(("提醒", "参考文献没标文献类型", "按 GB/T 7714 写 [J] 期刊、[M] 专著、[D] 学位论文、[EB/OL] 网页"))
        en = sum(1 for r in rf if re.search(r"[A-Za-z]{4,}", r) and not re.search(r"[一-鿿]", r))
        if rf and en == 0 and len(rf) >= 10:
            out.append(("提醒", "参考文献全是中文", "研究现状说「国内外」时补几篇外文文献"))
    return out
