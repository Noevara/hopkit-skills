"""申论·考公：按归纳概括、综合分析、提出对策、贯彻执行（公文）、文章写作五种题型出答题框架；按申论方格纸
（每行 25 格、段首空两格、标点不放行首）算答案写到第几格，查超字数和写得太少；对照材料或要点查采点，
查不分条、套话空话、口语和网络用语、对策没有主体、公文缺标题称谓落款、大作文没有标题和分论点；
出申论方格答题纸 Word（可以把答案填进去看格数）。不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from collections import Counter
from pathlib import Path

import hk_route as hk

TEXT_EXT = (".md", ".txt", ".docx")
COLS = 25
TYPES = ("概括", "分析", "对策", "公文", "作文")
ALIAS = {"归纳": "概括", "归纳概括": "概括", "概括题": "概括", "综合分析": "分析", "分析题": "分析", "提出对策": "对策",
         "解决问题": "对策", "对策题": "对策", "贯彻执行": "公文", "应用文": "公文", "公文题": "公文", "文章写作": "作文",
         "大作文": "作文", "议论文": "作文"}
LIMIT = {"概括": 200, "分析": 300, "对策": 300, "公文": 500, "作文": 1200}
LOW = {"作文": 1000}
PUNCT = "，。、；：？！”’）》」』〉…—,.;:?!)"

EMPTY = re.compile(r"高度重视|大力(?:加强|推进|发展|弘扬)|切实(?:提高|加强|做好)|全方位|多措并举|多管齐下|齐抓共管|"
                   r"形成合力|常抓不懈|久久为功|进一步(?:加强|提高|完善)|不断(?:提高|加强|完善)|积极(?:探索|推进)|"
                   r"有关部门|相关部门|各方面|方方面面|加大力度|提高认识|统一思想|营造(?:良好)?(?:的)?氛围")
ORAL = re.compile(r"我觉得|我认为|咱们|啥|挺(?:好|多|难)|特别好|老百姓说|没啥|整个(?:就是)?|其实吧|反正|蛮|超级|"
                  r"yyds|绝绝子|躺平|内卷|破防|打工人|天花板|卷起来|拉满|硬核|种草|割韭菜|凡尔赛")
SUBJECT = re.compile(r"政府|部门|街道|社区|村委|村|乡镇|学校|企业|平台|行业协会|协会|社会组织|志愿者|媒体|公众|居民|群众|"
                     r"家长|老师|医院|监管|执法|财政|人社|教育|民政|市场监管|文旅|交通|住建|农业|商务|卫健|公安|法院|网信")
NUMBERED = re.compile(r"(?m)^\s*(?:\d+[.、．]|[（(]\d+[)）]|[一二三四五六七八九十]+、|首先|其次|再次|最后|第[一二三四五六七八九十]|一是|二是|三是)")
GENRE = ("讲话稿", "倡议书", "宣传稿", "编者按", "调研报告", "简报", "建议书", "通知", "工作方案", "情况报告", "短评", "导言", "提纲", "发言稿", "推介词", "公开信")


def count_chars(s):
    return len(re.sub(r"\s+", "", s))


# ---------- 方格纸 ----------

def is_title(line, kind, i):
    return kind == "作文" and i == 0 and len(line) <= 30 and not re.search(r"[。！？；，]$", line)


def to_grid(text, kind):
    """按申论方格纸排：每行 25 格，段首空两格，标点不放行首（挤进上一格），两个数字或字母占一格。
    返回 (行列表, 写到第几格)。每行是 25 个格子里的字。"""
    rows = []
    lines = [l.strip() for l in text.replace("\r", "").split("\n") if l.strip()]
    for i, line in enumerate(lines):
        tokens = re.findall(r"[A-Za-z0-9]{1,2}|\S|\s", line)
        tokens = [t for t in tokens if not t.isspace()]
        if (is_title(line, kind, i) or kind == "公文" and i == 0 and len(tokens) <= COLS - 2
                and not re.search(r"[。！？；，：]$", line)):
            pad = max(0, (COLS - len(tokens)) // 2)
            rows.append(([""] * pad + tokens + [""] * COLS)[:COLS])
            continue
        if kind == "公文" and i >= len(lines) - 2 and i > 0 and len(tokens) <= 20 and not re.search(r"[。！？；，：]", line) \
                and not re.search(r"谢谢", line):
            rows.append(([""] * COLS + tokens + ["", ""])[-COLS:])
            continue
        cur = [] if kind == "公文" and re.search(r"^(?:尊敬的|各位|亲爱的|广大|全体|致|[^，。]{1,20}：$)", line) and line.endswith("：") else ["", ""]
        for t in tokens:
            if len(cur) == COLS:
                rows.append(cur)
                cur = []
            if not cur and t in PUNCT and rows:
                rows[-1][-1] += t
                continue
            cur.append(t)
        rows.append(cur + [""] * (COLS - len(cur)))
    if not rows:
        return [], 0
    last = rows[-1]
    used = max((j + 1 for j, c in enumerate(last) if c), default=0)
    return rows, (len(rows) - 1) * COLS + used


# ---------- 检查 ----------

def bigrams(s):
    s = re.sub(r"[^一-鿿A-Za-z0-9]", "", s)
    return {s[i:i + 2] for i in range(len(s) - 1)}


def point_hit(point, ans_grams, ans_flat):
    g = bigrams(point)
    if not g:
        return True
    core = re.sub(r"[^一-鿿A-Za-z0-9]", "", point)
    if core and core in ans_flat:
        return True
    return len(g & ans_grams) / len(g) >= 0.5


STOP = set("的了是在和与及对为把被将而就也都等这那其之以于中上下个们有不要会可能")


def material_terms(material, top=20):
    flat = re.sub(r"[^一-鿿]", "|", material)
    cnt = Counter()
    for n in (4, 3):
        for seg in flat.split("|"):
            for i in range(len(seg) - n + 1):
                w = seg[i:i + n]
                if w[0] in STOP or w[-1] in STOP:
                    continue
                cnt[w] += 1
    out = []
    for w, c in cnt.most_common(400):
        if c < 2:
            break
        if any(w in o or o in w for o in out):
            continue
        out.append(w)
        if len(out) >= top:
            break
    return out


def guess_kind(text):
    if any(g in text[:40] for g in GENRE) or re.search(r"^(?:尊敬的|各位|亲爱的)", text.strip(), re.M):
        return "公文"
    n = count_chars(text)
    if n >= 700:
        return "作文"
    if re.search(r"建议|措施|对策|应当|要(?:加强|建立|完善)", text) and NUMBERED.search(text):
        return "对策"
    if re.search(r"观点|我认为|这句话|说法|理解", text[:80]):
        return "分析"
    return "概括"


def check_answer(text, kind, limit=None, low=None, points=None, material=None):
    res = []
    flat = re.sub(r"\s+", "", text)
    limit = limit or LIMIT[kind]
    low = low or LOW.get(kind) or int(limit * 0.8)
    rows, cells = to_grid(text, kind)
    if re.search(r"【[^】]*】|待补|待定|TODO", text):
        res.append(("✘", "有没填的【】"))
    if cells > limit:
        res.append(("✘", f"按方格纸写到第 {cells} 格，超过 {limit} 字的要求（{count_chars(text)} 个字，段首空格和换行也占格）；超出的部分阅卷时可能不看或扣分，删掉重复和解释性的话"))
    elif cells < low:
        res.append(("⚠", f"写到第 {cells} 格，不到要求的 {low}；字数太少一般是要点没写全，回材料里再找"))
    if points:
        g, f = bigrams(text), re.sub(r"[^一-鿿A-Za-z0-9]", "", text)
        miss = [p for p in points if not point_hit(p, g, f)]
        hit = len(points) - len(miss)
        lv = "⚠" if miss and hit / len(points) < 0.8 else "·"
        res.append((lv, f"要点写到 {hit}/{len(points)} 条" + (f"；没写到：{'；'.join(miss[:8])}" if miss else "")))
    if material:
        terms = material_terms(material)
        if terms:
            used = [t for t in terms if t in flat]
            unused = [t for t in terms if t not in flat]
            lv = "⚠" if len(used) < len(terms) * 0.3 else "·"
            res.append((lv, f"材料里反复出现的词用上了 {len(used)}/{len(terms)} 个" + (f"；没用上的：{'、'.join(unused[:10])}（是要点的话尽量用材料原词）" if unused else "")))
    e = list(dict.fromkeys(m.group(0) for m in EMPTY.finditer(flat)))
    if len(e) >= 3:
        res.append(("⚠", f"套话 {len(e)} 处：「{'」「'.join(e[:6])}」；阅卷按要点给分，空话不得分还占格子，换成材料里具体的做法"))
    elif e:
        res.append(("·", f"套话：「{'」「'.join(e)}」，能换成具体做法就换"))
    o = list(dict.fromkeys(m.group(0) for m in ORAL.finditer(flat)))
    if o:
        res.append(("⚠", f"口语或网络用语：「{'」「'.join(o[:6])}」；申论用书面语"))
    if kind in ("概括", "对策", "分析") and count_chars(text) > 80 and not NUMBERED.search(text) and text.count("；") < 2:
        res.append(("⚠", "没有分条：概括和对策题按「1.」「2.」或「一是、二是」分条写，一条一个要点，阅卷好找"))
    if kind == "对策":
        items = [s for s in re.split(r"(?m)^\s*(?:\d+[.、．]|[一二三四五六七八九十]+、|[一二三四五六七八九十]是)", text) if s.strip()]
        if len(items) < 2:
            items = [l for l in text.splitlines() if l.strip()]
        items = [s for s in items if not re.search(r"[：:]\s*$", s.strip())]
        vague_sub = re.compile(r"有关部门|相关部门|各方面|各部门|方方面面|各方")
        nosub = [s.strip()[:12] for s in items if count_chars(s) > 10 and not SUBJECT.search(vague_sub.sub("", s))]
        if nosub and len(items) > 1:
            res.append(("⚠", f"{len(nosub)} 条对策没写谁来做（如「{nosub[0]}…」）：对策写成「主体 + 怎么做 + 达到什么效果」，主体写具体，别写「有关部门」"))
        vague = re.findall(r"(?:加强|强化|提高|完善|加大)[^，。；\n]{0,6}(?:力度|建设|管理|意识|水平)[，。；]", flat)
        if len(vague) >= 2:
            res.append(("·", f"「{'」「'.join(vague[:3])}」只有方向没有办法；材料里有具体做法的照着写（谁、用什么方式、做什么）"))
    if kind == "分析":
        if not re.search(r"认为|观点|正确|片面|合理|说明|指的是|意思是|体现了", flat[:80]):
            res.append(("·", "开头没亮观点：综合分析题第一句先表态（这个说法对不对、是什么意思）"))
        if not re.search(r"因此|所以|总之|综上|应当|要|需要", flat[-80:]):
            res.append(("·", "结尾没有落到结论或怎么做"))
    if kind == "公文":
        lines = [l.strip() for l in text.splitlines() if l.strip()]
        head = lines[0] if lines else ""
        genre = next((g for g in GENRE if g in flat), "")
        if not head or len(head) > 40 or re.search(r"[。；]$", head):
            res.append(("⚠", "缺标题：公文第一行写标题（如「关于……的倡议书」「在……上的讲话」）"))
        if genre in ("讲话稿", "发言稿", "倡议书", "公开信", "推介词") and not re.search(r"^(?:尊敬的|各位|亲爱的|广大|全体)", "\n".join(lines[1:3]), re.M):
            res.append(("⚠", f"{genre}缺称谓：标题下顶格写「各位……：」「广大……：」"))
        if genre in ("倡议书", "建议书", "通知", "公开信", "情况报告", "调研报告", "工作方案") and not re.search(r"\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日|[×X]{2,4}年|年\s*月\s*日", "\n".join(lines[-3:])):
            res.append(("⚠", f"{genre}缺落款：结尾右下写单位名称和日期（题目没给就写「××年×月×日」）"))
        if genre in ("讲话稿", "发言稿") and not re.search(r"谢谢|讲完|讲这些|发言完毕", flat[-30:]):
            res.append(("·", "讲话稿结尾一般有「谢谢大家」"))
        if genre == "倡议书" and not re.search(r"让我们|倡议|号召", flat):
            res.append(("·", "倡议书结尾一般有「让我们……」的号召"))
        if not genre:
            res.append(("·", "没认出文种：标题里写明文种（讲话稿、倡议书、宣传稿、编者按、简报、建议书等）"))
    if kind == "作文":
        lines = [l.strip() for l in text.splitlines() if l.strip()]
        if not lines or not is_title(lines[0], "作文", 0):
            res.append(("⚠", "没有标题：大作文第一行居中写标题，标题最好直接点出总论点"))
        paras = lines[1:] if lines and is_title(lines[0], "作文", 0) else lines
        if len(paras) < 4:
            res.append(("⚠", f"只有 {len(paras)} 段：大作文一般 5～8 段（开头、三个分论点、结尾）"))
        elif len(paras) > 10:
            res.append(("·", f"{len(paras)} 段，段太碎；每个分论点一段，写透"))
        if paras and count_chars(paras[0]) > 250:
            res.append(("·", f"开头 {count_chars(paras[0])} 字太长；开头 150～200 字，引材料后亮出总论点"))
        long = [i + 1 for i, p in enumerate(paras) if count_chars(p) > 400]
        if long:
            res.append(("·", f"第 {'、'.join(map(str, long))} 段超过 400 字，拆开或删减"))
        mids = paras[1:-1]
        claims = [p for p in mids if 4 <= len(re.split(r"[。！？；]", p)[0]) <= 40]
        if len(mids) >= 2 and len(claims) < 2:
            res.append(("⚠", "分论点不清楚：中间每段第一句写这一段的分论点（一句话、40 字以内），阅卷先看段首"))
        if re.search(r"我觉得|我认为|我想", flat):
            res.append(("·", "大作文少用「我觉得」，直接陈述观点"))
    order = {"✘": 0, "⚠": 1}
    return sorted(res, key=lambda x: order.get(x[0], 2)), rows, cells


# ---------- 题目 ----------

def parse_question(q):
    """从题目里认题型和字数：返回 (题型或 None, 上限或 None, 下限或 None)。"""
    q = q or ""
    kind = None
    if re.search(r"文章|议论文|自选角度|立意", q) and re.search(r"\d{3,4}\s*字", q):
        kind = "作文"
    elif any(g in q for g in GENRE) or re.search(r"文种|格式规范|拟写", q):
        kind = "公文"
    elif re.search(r"对策|建议|措施|怎么办|如何(?:解决|应对|改进)|解决(?:办法|思路)", q):
        kind = "对策"
    elif re.search(r"分析|理解|谈谈.*看法|评价|含义|意思|启示", q):
        kind = "分析"
    elif re.search(r"概括|归纳|梳理|总结|指出", q):
        kind = "概括"
    lo = hi = None
    m = re.search(r"(\d{2,4})\s*[～~—\-至到]\s*(\d{2,4})\s*字", q)
    if m:
        lo, hi = int(m.group(1)), int(m.group(2))
    else:
        m = re.search(r"(?:不超过|不多于|限|字数)\s*(\d{2,4})\s*字", q) or re.search(r"(\d{2,4})\s*字(?:以内|左右)", q)
        if m:
            hi = int(m.group(1))
            if "左右" in q[m.start():m.end() + 2]:
                lo, hi = int(hi * 0.9), int(hi * 1.1)
    return kind, hi, lo


def pick_kind(s):
    if not s:
        return None
    s = s.strip()
    k = ALIAS.get(s, s)
    if k not in TYPES:
        k = next((t for t in TYPES if t in s), None) or next((v for a, v in ALIAS.items() if a in s), None)
    if not k:
        raise hk.UserError(f"题型写：{'、'.join(TYPES)}（也认归纳概括、综合分析、提出对策、贯彻执行、文章写作）")
    return k


# ---------- 答题框架 ----------

FRAME = {
    "概括": {
        "name": "归纳概括题",
        "steps": ["审题：圈出概括什么（问题、原因、做法、特点、变化、经验）、哪几则材料、字数和「全面、准确、有条理」这类要求",
                  "找点：逐段读，看段首段尾、「但是」「因此」后面、数据和群众原话；一句一个点，记材料原词",
                  "合并：意思相同的并成一条，按主体或逻辑（先问题后原因、先政府后社会）排",
                  "写：先一句总括，再分条，每条「关键词＋材料里的具体表现」，不写自己的评论"],
        "tpl": "【概括对象】主要有以下几个方面：\n1.【关键词】：【材料里的具体表现】。\n2.【关键词】：【材料里的具体表现】。\n3.【关键词】：【材料里的具体表现】。\n4.【关键词】：【材料里的具体表现】。",
        "tips": ["阅卷按要点给分，一个点一般 1～2 分，宁可多写点、少写解释", "用材料原词，不要换成自己的说法",
                 "字数紧就删解释留关键词；字数富余再补材料里的表现"],
    },
    "分析": {
        "name": "综合分析题",
        "steps": ["审题：分清是解释词句（是什么意思）、评价观点（对不对）、分析现象（为什么）、还是启示类",
                  "表态或解释：第一句亮观点，或者解释这句话的字面意思和深层意思",
                  "分析：结合材料写原因、影响、正反两面；用材料里的事例，不空发议论",
                  "落脚：最后一句落到结论或怎么做"],
        "tpl": "【亮观点：这句话说的是……／这个说法是片面的……】\n一是【原因或含义 1】，【材料依据】；\n二是【原因或含义 2】，【材料依据】；\n三是【影响或另一面】，【材料依据】。\n因此，【结论或怎么做】。",
        "tips": ["开头别绕，第一句就是得分点", "观点题避免全盘肯定或全盘否定，「有合理之处，但……」更稳",
                 "对策部分简短点到即可，不是对策题"],
    },
    "对策": {
        "name": "提出对策题",
        "steps": ["审题：看是「针对问题提对策」还是「借鉴经验提对策」，对策要能落地",
                  "找来源：问题倒推（每个问题对应一条对策）、材料里别处的成功做法、专家和群众的建议",
                  "写：每条「主体＋怎么做（具体办法）＋达到什么效果」，主体写具体（街道、市场监管部门、平台）",
                  "排：按重要程度或主体排，分条写"],
        "tpl": "针对【问题】，可以从以下几方面着手：\n1.【主体】要【具体做法】，【达到的效果】。\n2.【主体】要【具体做法】，【达到的效果】。\n3.【主体】要【具体做法】，【达到的效果】。\n4.【主体】要【具体做法】，【达到的效果】。",
        "tips": ["「加强管理」「提高意识」只有方向没有办法，不得分或少得分", "材料里有现成的做法就照着写",
                 "超出职权的对策（区县部门去改法律）不写"],
    },
    "作文": {
        "name": "文章写作（大作文）",
        "steps": ["审题立意：从给定的那句话或材料主题里找关键词，总论点就围绕它，不跑题、不自创主题",
                  "列提纲：标题＋总论点＋三个分论点（并列：是什么、为什么、怎么做；或递进：从个人到社会到国家）",
                  "写：开头 150～200 字引材料亮总论点；每个分论点一段 250～350 字（论点句＋道理＋事例＋小结）；结尾 100～150 字总结升华",
                  "查：每段第一句是不是分论点、句式是否一致、字数在要求区间内"],
        "tpl": "【标题：直接点出总论点】\n　　【开头：材料或背景一两句】。【总论点】。\n　　【分论点一】。【道理】。【材料或现实事例】。【小结一句】。\n　　【分论点二】。【道理】。【事例】。【小结】。\n　　【分论点三】。【道理】。【事例】。【小结】。\n　　【结尾：回扣总论点，展望或号召】。",
        "tips": ["标题、开头、分论点、结尾是阅卷先看的四处", "事例优先用给定材料里的，再用新闻和身边的真实例子，别编数据",
                 "字数不到下限扣分重，写不完宁可最后一段短一点也要收尾"],
    },
}

GENRE_TPL = {
    "讲话稿": ("在【会议或活动名称】上的讲话", "各位【听众】：", ["开头：问好、说明讲话的背景和目的", "主体：分条讲事实、意义、要求（三点左右）", "结尾：提出希望或号召"], "谢谢大家！", False),
    "发言稿": ("在【会议名称】上的发言", "各位领导、同事们：", ["开头：表明身份和发言主题", "主体：讲做法、成效、体会或建议", "结尾：表态"], "我的发言完毕，谢谢大家！", False),
    "倡议书": ("关于【事项】的倡议书", "广大【对象】：", ["开头：背景和倡议的意义", "主体：倡议内容分条写，每条具体能做到", "结尾：让我们……的号召"], "【发起单位】\n××年×月×日", True),
    "公开信": ("致【对象】的一封信", "亲爱的【对象】：", ["开头：问候、写信缘由", "主体：说明情况、讲道理、提出请求或建议", "结尾：表达期望和感谢"], "【写信单位】\n××年×月×日", True),
    "宣传稿": ("【吸引人的标题，点明主题】", "", ["开头：用事例、数据或问题引出", "主体：讲清是什么、为什么、怎么做（政策要点、办理方式）", "结尾：号召或提示"], "", False),
    "编者按": ("编者按", "", ["交代背景：为什么编发这组材料", "概括内容：材料讲了什么", "点明意义：值得思考什么、希望读者怎样"], "", False),
    "简报": ("【单位】工作简报（第×期）", "", ["报头：期号、编发单位、日期", "标题＋导语：一句话说清什么事", "主体：做法、成效、存在的问题和下一步"], "报：【】 送：【】 发：【】", False),
    "建议书": ("关于【事项】的建议", "【收文单位】：", ["开头：背景和问题", "主体：建议分条写，每条有主体和具体办法", "结尾：「以上建议，请予研究采纳」"], "【建议人或单位】\n××年×月×日", True),
    "情况报告": ("关于【事项】情况的报告", "【上级单位】：", ["开头：报告缘由", "主体：基本情况、问题和原因、下一步打算", "结尾：「特此报告」"], "【报告单位】\n××年×月×日", True),
    "短评": ("【观点式标题】", "", ["开头：引事例、亮观点", "主体：分析原因、意义或问题", "结尾：提出看法或建议"], "", False),
    "推介词": ("【地方或产品】推介词", "各位【来宾】：", ["开头：问好、引出推介对象", "主体：特色和优势分条写（资源、文化、政策、服务）", "结尾：真诚邀请"], "谢谢大家！", False),
}


def show_frame(kind, genre=None, topic=None):
    out = []
    if kind == "公文":
        g = genre or "倡议书"
        if g not in GENRE_TPL:
            raise hk.UserError(f"公文文种写：{'、'.join(GENRE_TPL)}")
        title, call, body, end, sign = GENRE_TPL[g]
        out.append(f"【贯彻执行题·{g}】")
        out.append("做法：先定文种和身份（以谁的名义、写给谁），再从材料里找要写的内容，最后套格式；格式分一般 3～5 分，内容按要点给。")
        out.append("\n格式：")
        out.append(f"  标题（居中）：{title}")
        if call:
            out.append(f"  称谓（顶格）：{call}")
        for b in body:
            out.append(f"  {b}")
        if end:
            out.append(f"  结尾／落款：{end.replace(chr(10), ' ／ ')}" + ("（右下，单位和日期题目没给就写 ××）" if sign else ""))
        out.append("\n要点：语气按身份和对象来（对群众亲切、对上级规范）；材料里的事实和数据照用，不编；字数紧时先保格式和要点。")
        return "\n".join(out)
    f = FRAME[kind]
    out.append(f"【{f['name']}】默认 {LIMIT[kind]} 字以内（以题目为准）")
    out.append("\n步骤：")
    for i, s in enumerate(f["steps"], 1):
        out.append(f"  {i}. {s}")
    tpl = f["tpl"]
    if kind == "作文" and topic:
        tpl = tpl.replace("【标题：直接点出总论点】", f"【标题，如：让{topic}落到实处／以{topic}推动……／{topic}贵在……】")
    out.append("\n答题模板（【】换成材料里的内容）：")
    out.append(tpl)
    out.append("\n提醒：")
    for t in f["tips"]:
        out.append(f"  · {t}")
    return "\n".join(out)


# ---------- 答题纸 Word ----------

def _doc():
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(1.8)
    sec.top_margin = sec.bottom_margin = Cm(1.8)
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    st.font.size = Pt(10.5)
    st.paragraph_format.space_after = Pt(2)
    return doc


def _borders(table, color="9DBFA9"):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tblPr = table._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:color"), color)
        b.append(e)
    tblPr.append(b)
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    tblPr.append(lay)
    mar = OxmlElement("w:tblCellMar")
    for edge in ("top", "left", "bottom", "right"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:w"), "0")
        e.set(qn("w:type"), "dxa")
        mar.append(e)
    tblPr.append(mar)


def _shade(cell, fill):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear")
    sh.set(qn("w:color"), "auto")
    sh.set(qn("w:fill"), fill)
    cell._tc.get_or_add_tcPr().append(sh)


def write_sheet(out, kind, limit, low, question=None, answer=None, results=None, cells=0, label=None):
    from docx.enum.table import WD_ROW_HEIGHT_RULE
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
    doc = _doc()
    h = doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = h.add_run("申论答题纸")
    r.bold, r.font.size = True, Pt(16)
    r.font.name = "Times New Roman"
    r._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
    rng = f"{low}～{limit} 字" if kind == "作文" or low and low != int(limit * 0.8) else f"不超过 {limit} 字"
    info = doc.add_paragraph()
    info.add_run(f"{label or ''}{'　' if label else ''}题型：{FRAME[kind]['name'] if kind in FRAME else '贯彻执行题（公文）'}　字数：{rng}　每行 {COLS} 格，右边数字是写到第几格").font.size = Pt(9.5)
    if question:
        q = doc.add_paragraph()
        rq = q.add_run("题目：" + question.strip())
        rq.font.size = Pt(9.5)
        rq.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
    rows = to_grid(answer, kind)[0] if answer else []
    need = -(-limit // COLS)
    nrows = max(need + (4 if kind == "作文" else 2), len(rows))
    w, side = Cm(0.66), Cm(0.9)
    t = doc.add_table(rows=nrows, cols=COLS + 1)
    t.autofit = False
    _borders(t)
    for i in range(nrows):
        row = t.rows[i]
        row.height = Cm(0.66)
        row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        trPr = row._tr.get_or_add_trPr()
        cant = OxmlElement("w:cantSplit")
        trPr.append(cant)
        data = rows[i] if i < len(rows) else [""] * COLS
        for j in range(COLS + 1):
            c = row.cells[j]
            c.width = w if j < COLS else side
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            pos = i * COLS + j + 1
            if j < COLS:
                if pos > limit:
                    _shade(c, "EDEDED")
                if data[j]:
                    rr = p.add_run(data[j])
                    rr.font.size = Pt(11) if len(data[j]) == 1 else Pt(8)
            else:
                end = (i + 1) * COLS
                mark = ""
                if i == need - 1:
                    mark = str(limit)
                elif end % 100 == 0:
                    mark = str(end)
                if mark:
                    rr = p.add_run(mark)
                    rr.font.size = Pt(7)
                    rr.font.color.rgb = RGBColor(0xC0, 0x39, 0x2B) if i == need - 1 else RGBColor(0x88, 0x88, 0x88)
            tcPr = c._tc.get_or_add_tcPr()
            va = OxmlElement("w:vAlign")
            va.set(qn("w:val"), "center")
            tcPr.append(va)
            if j == COLS:
                nb = OxmlElement("w:tcBorders")
                for edge in ("top", "bottom", "right", "insideH"):
                    e = OxmlElement(f"w:{edge}")
                    e.set(qn("w:val"), "nil")
                    nb.append(e)
                tcPr.append(nb)
    note = doc.add_paragraph()
    note.paragraph_format.space_before = Pt(4)
    nr = note.add_run("灰色格子超出字数上限；段首空两格，标点不放在行首，两个数字或字母占一格。")
    nr.font.size = Pt(8.5)
    nr.font.color.rgb = RGBColor(0x77, 0x77, 0x77)
    if answer is not None:
        doc.add_paragraph()
        s = doc.add_paragraph()
        rs = s.add_run(f"按方格纸写到第 {cells} 格（{count_chars(answer)} 个字），上限 {limit}")
        rs.bold = True
        for lv, m in results or [("✔", "没发现明显的问题")]:
            pr = doc.add_paragraph()
            rr = pr.add_run(f"{lv} {m}")
            rr.font.size = Pt(10)
            if lv == "✘":
                rr.font.color.rgb = RGBColor(0xC0, 0x39, 0x2B)
            elif lv == "⚠":
                rr.font.color.rgb = RGBColor(0xB9, 0x77, 0x0E)
    doc.save(str(out))


# ---------- 命令 ----------

SAMPLE_Q = "根据给定资料 3，针对 A 社区老旧小区加装电梯难的问题，提出解决对策。（20 分）要求：对策具体可行，条理清楚，不超过 300 字。"
SAMPLE_POINTS = "征求意见；费用分摊；低楼层补偿；财政补贴；简化审批；一站式办理；公积金提取；专业机构评估；矛盾调解；后期维保"
SAMPLE = """我觉得加装电梯这个事情其实吧挺难的，要高度重视，多措并举，形成合力。
要加强宣传力度，提高认识，统一思想，营造良好氛围，让老百姓都支持。
要进一步完善相关政策，有关部门要加大力度，积极探索新的办法，让加装电梯工作更加顺利。
还要加强管理，提高居民的意识。低楼层的居民反对的话要做好工作，反正大家都是邻居，没啥过不去的。
总之，加装电梯是民生实事，各方面要齐抓共管，常抓不懈，久久为功，相信一定能够把这件好事办好办实，让居民的幸福感拉满。"""


def read_answer(a):
    if getattr(a, "text", None):
        return a.text.replace("\\n", "\n"), None
    if not a.file:
        raise hk.UserError("给答案文件（txt / md / Word），或者用 --text 直接贴")
    f = hk.need_file(a.file, *TEXT_EXT)
    return hk.read_text(f), f


def read_points(s):
    if not s:
        return None
    p = Path(s).expanduser()
    if len(s) < 200 and p.suffix.lower() in TEXT_EXT and p.is_file():
        s = hk.read_text(p)
    pts = [re.sub(r"^\s*(?:\d+[.、．]|[（(]\d+[)）]|[-*·•])\s*", "", x).strip() for x in re.split(r"[；;\n|]", s)]
    return [x for x in pts if x] or None


def read_material(s):
    if not s:
        return None
    p = hk.need_file(s, *TEXT_EXT)
    return hk.read_text(p)


def resolve(a, text=None):
    """题型和字数：--kind > 题目里认 > 从答案猜。"""
    qk, qhi, qlo = parse_question(a.q)
    kind = pick_kind(a.kind) or qk or (guess_kind(text) if text else None)
    if not kind:
        raise hk.UserError(f"用 --kind 指定题型：{'、'.join(TYPES)}，或者用 --q 贴题目")
    limit = a.limit or qhi or LIMIT[kind]
    low = a.low or qlo or (LOW[kind] if kind in LOW and limit == LIMIT[kind] else None) or int(limit * (0.83 if kind == "作文" else 0.8))
    if not 50 <= limit <= 3000:
        raise hk.UserError("--limit 在 50 到 3000 之间")
    return kind, limit, low, bool(a.kind or qk)


def cmd_sample(a):
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "示例申论答案.txt")
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"题目：{SAMPLE_Q}\n")
    print(f"已存：{out}\n故意写了口语、套话、没分条、对策没有主体、只有方向没有办法、要点没写到这些问题；")
    print(f'跑 check {out.name} --q "{SAMPLE_Q}" --points "{SAMPLE_POINTS}" 看看')
    return 0


def cmd_frame(a):
    kind = pick_kind(a.kind) or parse_question(a.q)[0]
    genre = a.genre or (next((g for g in GENRE_TPL if g in (a.q or "")), None))
    if not kind:
        raise hk.UserError(f"写题型：{'、'.join(TYPES)}，或者用 --q 贴题目")
    if a.q:
        _, hi, lo = parse_question(a.q)
        if hi:
            print(f"题目要求：{f'{lo}～' if lo else '不超过 '}{hi} 字\n")
    print(show_frame(kind, genre, a.topic))
    return 0


def cmd_check(a):
    text, f = read_answer(a)
    if not text.strip():
        raise hk.UserError("答案是空的")
    kind, limit, low, sure = resolve(a, text)
    points = read_points(a.points)
    material = read_material(a.material)
    res, rows, cells = check_answer(text, kind, limit, low, points, material)
    print(f"检查：{f.name if f else '贴的答案'}　题型：{kind}{'' if sure else '（猜的，不对就加 --kind）'}　{count_chars(text)} 个字，按方格纸写到第 {cells} 格（第 {len(rows)} 行），要求 {low}～{limit}\n")
    for lv, m in res or [("✔", "没发现明显的问题")]:
        print(f"{lv} {m}")
    if not points and not material:
        print("\n加 --points 给参考要点（分号隔开或一行一个），或 --material 给材料，能查采点。")
    if a.sheet:
        out = hk.new_path(Path(a.sheet).expanduser())
        write_sheet(out, kind, limit, low, a.q, text, res, cells)
        print(f"\n已存答题纸：{out}")
    return 0


def cmd_sheet(a):
    text = None
    if a.fill:
        text = hk.read_text(hk.need_file(a.fill, *TEXT_EXT))
    kind, limit, low, _ = resolve(a, text)
    res = cells = None
    if text:
        res, _, cells = check_answer(text, kind, limit, low, read_points(a.points), None)
    name = f"申论答题纸_{kind}{limit}字.docx"
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / name)
    write_sheet(out, kind, limit, low, a.q, text, res, cells or 0, a.label)
    rows = -(-limit // COLS)
    print(f"{FRAME[kind]['name'] if kind in FRAME else '贯彻执行题（公文）'}，{limit} 字 = {rows} 行（每行 {COLS} 格），灰格是超出部分")
    if text:
        print(f"填进去了：写到第 {cells} 格；检查结果在答题纸下面")
    print(f"已存：{out}")
    return 0


def doctor():
    import docx
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="sl.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def q(c):
        c.add_argument("--kind", help=f"题型：{'、'.join(TYPES)}")
        c.add_argument("--q", help="题目原文（会从里面认题型和字数）")
        c.add_argument("--limit", type=int, help="字数上限")
        c.add_argument("--low", type=int, help="字数下限")

    c = s.add_parser("sample", help="出一份写得有问题的示例答案")
    c.add_argument("--out")
    c = s.add_parser("frame", help="出答题框架和模板")
    c.add_argument("kind", nargs="?", help=f"题型：{'、'.join(TYPES)}")
    c.add_argument("--q", help="题目原文")
    c.add_argument("--genre", help=f"公文文种：{'、'.join(GENRE_TPL)}")
    c.add_argument("--topic", help="大作文的主题词")
    c = s.add_parser("check", help="检查答案：格数、要点、套话、格式")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    q(c)
    c.add_argument("--points", help="参考要点：分号隔开，或一行一个的文件")
    c.add_argument("--material", help="材料文件（txt、md、Word）")
    c.add_argument("--sheet", help="同时把答案填进答题纸，存成这个 Word")
    c = s.add_parser("sheet", help="出申论方格答题纸 Word")
    q(c)
    c.add_argument("--fill", help="把这个答案填进去")
    c.add_argument("--points")
    c.add_argument("--label", help="题号，如 第三题")
    c.add_argument("--out")
    return hk.run(p, {"sample": cmd_sample, "frame": cmd_frame, "check": cmd_check, "sheet": cmd_sheet}, argv)


if __name__ == "__main__":
    sys.exit(main())
