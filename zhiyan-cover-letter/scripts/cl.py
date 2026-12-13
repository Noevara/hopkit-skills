"""求职信·自我介绍：按岗位要求（JD）和自己的经历，出投简历用的求职信（邮件主题 + 正文）、1 分钟和 3 分钟面试自我介绍、
岗位要求对照表（Word）；检查求职信和自我介绍：岗位要求写到了几条、空话套话（吃苦耐劳、学习能力强）、没有数字和结果、
字数和说的时长、公司名岗位名写错（投上一家留下的）、没填的【】、低姿态、和岗位无关的个人信息、联系方式。不联网。"""
from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
from pathlib import Path

import hk_route as hk

TEXT_EXT = (".md", ".txt", ".docx")
SPEED = 230  # 面试时说话大约每分钟 230 字

# ---------- 岗位要求 ----------

REQ_HEAD = re.compile(r"(?:任职|岗位|职位|应聘|招聘)?(?:要求|资格|条件)|我们希望你|你需要|加分项")
DUTY_HEAD = re.compile(r"(?:岗位|工作|职位)?(?:职责|内容|描述)|你将负责|你要做")
LEAD = re.compile(r"^(?:熟练掌握|熟练使用|熟练运用|熟练|熟悉|了解|掌握|精通|具备|具有|拥有|能够|能|会|有|对|"
                  r"良好的|较强的|优秀的|出色的|一定的|扎实的|很强的|强烈的|较好的|基本的|相关的?)+")
TAIL = re.compile(r"(?:者优先|优先考虑|优先|以上学历|及以上学历|及以上|以上|学历|等相关|等|相关经验|实习经验|工作经验|实习|经验|能力|者|的|技能|工具|软件)+$")
STOP = {"相关专业", "专业", "工作", "岗位", "要求", "学历", "以上", "年龄", "性别", "不限", "身体健康", "公司", "我们", "团队", "优先",
        "本岗位", "相关工作", "工作经验", "全日制", "统招"}
SOFT = re.compile(r"沟通|团队|合作|责任心|责任感|抗压|学习|主动|细心|认真|踏实|执行力|吃苦|积极|逻辑|表达|服务意识|自驱|热爱|热情|耐心|"
                  r"英语|普通话|文字功底|写作")
DEGREE = re.compile(r"(大专|专科|本科|硕士|研究生|博士)(?:及以上|以上)?(?:学历)?")
YEARS = re.compile(r"(\d+|[一二两三四五六七八九十])\s*年(?:及|或)?以上.{0,8}?(?:经验|工作)")
EN = re.compile(r"(?<![A-Za-z])[A-Z][A-Za-z+#.]*[A-Za-z+#]?(?:\s?\d+)?(?:\s[A-Z][A-Za-z+#]*)*(?![A-Za-z])")
EN_STOP = {"requirements", "requirement", "responsibilities", "experience", "proficient", "strong", "good", "excellent", "ability",
           "knowledge", "bachelor", "master", "degree", "familiar", "skills", "skill", "plus", "preferred", "must", "nice", "job",
           "description", "the", "we", "you", "our", "and", "or", "with", "in", "of", "to", "at", "is", "are", "a", "an", "etc",
           "qualifications", "qualification", "years", "year", "team", "work", "working", "able", "basic", "solid"}
CERT = re.compile(r"CET-?\s?[46]|英语[四六]级|[四六]级|专[四八]|雅思\s*\d?(?:\.\d)?|托福|教师资格证?|普通话[一二]级[甲乙]等|普通话|会计证|初级会计|"
                  r"中级会计|CPA|注册会计师|ACCA|CFA|法律职业资格|司法考试|驾照|驾驶证|C1|计算机[二三]级|PMP|心理咨询师|人力资源管理师|执业药师|"
                  r"护士执业|教资|证券从业|基金从业|银行从业")


def clean_line(l):
    return re.sub(r"^\s*(?:[-*•·]|\d+\s*[.、)）]|[（(]\d+[)）]|[一二三四五六七八九十]+、)\s*", "", l).strip()


def jd_sections(text):
    lines = [l for l in text.splitlines() if l.strip()]
    req, duty, cur = [], [], None
    for l in lines:
        s = clean_line(l)
        if len(s) <= 14 and REQ_HEAD.search(s):
            cur = req
            continue
        if len(s) <= 14 and DUTY_HEAD.search(s):
            cur = duty
            continue
        if cur is not None:
            cur.append(s)
    if not req and not duty:
        req = [clean_line(l) for l in lines]
    return req, duty


MAJOR_CUT = re.compile(r"(?:等)?(?:相关|相近|类)?专业.*$")


def jd_keywords(text):
    """从岗位要求里挑关键词：[(词, 类别, 原句)]，类别：学历 / 年限 / 证书 / 工具 / 能力 / 素质"""
    req, duty = jd_sections(text)
    out, seen = [], set()

    def add(k, kind, src):
        k = k.strip(" ：:，,；;。.、")
        key = k.lower()
        if not k or key in seen or k in STOP:
            return
        seen.add(key)
        out.append((k, kind, src))

    for src in (req or duty):
        for m in DEGREE.finditer(src):
            add(m[1], "学历", src)
        for m in YEARS.finditer(src):
            add(f"{m[1]} 年以上经验", "年限", src)
        for m in CERT.finditer(src):
            add(m[0], "证书", src)
        for m in EN.finditer(src):
            w = " ".join(x for x in m[0].split() if x.lower() not in EN_STOP).strip(" .")
            if len(w) >= 2 and w.lower() not in EN_STOP:
                add(w, "工具", src)
        rest = DEGREE.sub("", YEARS.sub("", CERT.sub("", EN.sub("", src))))
        if re.search(r"专业", rest):
            head = MAJOR_CUT.sub("", rest)
            majors = [TAIL.sub("", LEAD.sub("", x)) for x in re.split(r"[，,；;、/及和与或\s]+", head)]
            majors = [x.strip(" .：:") for x in majors]
            majors = [x for x in majors if 2 <= len(x) <= 8 and x not in STOP and re.search(r"[一-鿿]", x)]
            if majors:
                add("/".join(majors), "专业", src)
            rest = re.sub(r"[^，,；;。]*专业[^，,；;。]*", "", rest)
        for piece in re.split(r"[，,；;。、/及和与或（）()：:\s]+|以及|并且|并能|且", rest):
            p = TAIL.sub("", LEAD.sub("", piece.strip()))
            p = TAIL.sub("", LEAD.sub("", p))
            p = p.strip(" ：:，,；;。.、")
            if 2 <= len(p) <= 8 and re.search(r"[一-鿿]", p) and not re.fullmatch(r"[\d一二三四五六七八九十年月岁以上下左右周]+", p):
                add(p, "素质" if SOFT.search(p) else "能力", src)
    return out[:30]


def bigr(s):
    s = re.sub(r"[\s\W_]+", "", s.lower())
    return {s[i:i + 2] for i in range(len(s) - 1)} or {s}


def covered(k, kind, text):
    """这个要求在文中有没有写到：True / 'part' / False"""
    low = text.lower()
    if kind == "学历":
        return bool(re.search(r"本科|硕士|研究生|博士|大专|专科|学士", text))
    if kind == "专业":
        if any(x in text for x in k.split("/")):
            return True
        return "part" if "专业" in text else False
    if kind == "年限":
        return bool(re.search(r"\d+\s*年.{0,8}(?:经验|工作|从事)|工作\s*\d+\s*年|实习", text)) or "part"
    if k.lower() in low:
        return True
    if kind == "证书" and re.search(r"[四六]级|CET", k, re.I) and re.search(r"[四六]级|CET", text, re.I):
        return True
    b = bigr(k)
    hit = len(b & bigr(text)) / len(b)
    return "part" if hit >= 0.5 else False


# ---------- 检查 ----------

EMPTY = re.compile(r"吃苦耐劳|认真负责|踏实肯干|积极向上|乐观开朗|性格开朗|活泼开朗|热爱生活|学习能力强|学习能力较强|抗压能力强|沟通能力强|"
                   r"团队合作精神|团队协作能力|有责任心|责任心强|执行力强|适应能力强|善于沟通|勤奋好学|任劳任怨|"
                   r"综合素质|全面发展|德智体|严格要求自己|不断提升自己|虚心学习|一颗.{0,4}的心|热情似火|满腔热血")
BEG = re.compile(r"求求|恳请|恳求|给我一个机会|给我一次机会|无论什么岗位|什么岗位都|工资多少都|不要工资|不计报酬|免费试用|"
                 r"千里马|伯乐|不胜感激|感激不尽|百忙之中|冒昧打扰")
PRIVATE = [(r"(?<!\d)\d{17}[\dXx](?!\d)", "身份证号"), (r"已婚|未婚|已育|未育|婚育|婚姻状况|单身", "婚育情况"),
           (r"身高\s*\d+\s*(?:cm|厘米|米)?|体重\s*\d+\s*(?:kg|公斤|斤)?|\d+\s*(?:cm|厘米|kg|公斤)", "身高体重"), (r"血型|星座|属相|生肖", "血型星座"),
           (r"期望(?:薪资|工资|月薪)|薪资要求|月薪\s*\d", "薪资要求")]
BRAG = re.compile(r"精通")
PLACEHOLDER = re.compile(r"【[^】]*】|×{2,}|[xX]{3,}|XX(?![a-zA-Z])|某某|TODO|待补")
ORG = re.compile(r"([一-鿿A-Za-z0-9]{2,14}?)(有限责任公司|股份有限公司|有限公司|公司|集团|银行|医院|研究院|事务所)")
ORG_SKIP = re.compile(r"^(?:贵|该|本|这家|那家|我们|你们|上家|前|原|一家|某|各|大|小|子|分|总|母|上市|互联网|外资|国企|民营|私营|科技|"
                      r"实习|实习的|工作的|任职的|的|在|于|到|去|进入|加入)+")
JOB = re.compile(r"应聘(?:贵公司|贵司|贵单位|贵校|贵院|您公司|你们)?(?:的)?(?:「|“)?([^\s，。,、；;「」“”（(]{2,14}?)(?:」|”)?(?:岗位|职位|一职|岗)")


def guess_kind(text):
    if re.search(r"面试官|各位老师|大家好|我叫|我的名字是|下面.{0,4}介绍", text[:120]) and not re.search(r"此致|敬礼|附件|简历附", text):
        return "自我介绍"
    return "求职信"


def check_text(text, kind, jd=None, company=None, job=None, minutes=None):
    res = []
    flat = re.sub(r"\s+", "", text)
    n = count(text)
    hp = list(dict.fromkeys(PLACEHOLDER.findall(text)))
    if hp:
        res.append(("✘", f"有没填的地方：{'、'.join(hp[:8])}"))
    if kind == "求职信":
        if n < 200:
            res.append(("·", f"{n} 字，有点短，说不清为什么适合这个岗位；300～700 字比较合适"))
        elif n > 900:
            res.append(("⚠", f"{n} 字，太长了，招聘的人看求职信一般只扫一眼；压到 700 字以内，细节放简历"))
        if not re.search(r"尊敬的|您好|你好|HR|招聘|负责人|老师", flat[:40]):
            res.append(("·", "开头没有称呼，加一句「尊敬的××公司招聘负责人：」"))
        if not re.search(r"1[3-9]\d{9}|@|电话|手机|微信|邮箱", flat):
            res.append(("⚠", "没留联系方式，结尾写上手机号和邮箱"))
        if not re.search(r"简历|附件", flat):
            res.append(("·", "没提简历，结尾说一句「简历在附件里」"))
    else:
        sec = round(n / SPEED * 60)
        want = minutes or (1 if n < 420 else 3)
        lo, hi = want * 60 * 0.8, want * 60 * 1.15
        tip = f"{n} 字，正常语速说大约 {sec // 60} 分 {sec % 60} 秒"
        if sec > hi:
            res.append(("⚠", f"{tip}，超过 {want} 分钟了；{want} 分钟大约 {want * SPEED} 字，删掉和岗位关系不大的经历"))
        elif sec < lo:
            res.append(("·", f"{tip}，不到 {want} 分钟；可以补一段经历的细节（做了什么、结果怎样）"))
        else:
            res.append(("·", f"{tip}，{want} 分钟正合适"))
        if re.search(r"毕业于.{0,30}(?:小学|初中|高中)", flat):
            res.append(("·", "讲到了中小学，面试只讲最高学历和相关经历就行"))
        if not re.search(r"谢谢|感谢", flat[-30:]):
            res.append(("·", "结尾加一句「谢谢各位面试官」，让对方知道你说完了"))
    if jd:
        kws = jd_keywords(jd)
        hard = [(k, kd) for k, kd, _ in kws if kd != "素质"]
        miss = [k for k, kd in hard if covered(k, kd, text) is False]
        part = [k for k, kd in hard if covered(k, kd, text) == "part"]
        if hard:
            got = len(hard) - len(miss) - len(part)
            lv = "⚠" if len(miss) > len(hard) / 2 else "·"
            res.append((lv, f"岗位要求里的 {len(hard)} 个硬条件，写到 {got} 个" + (f"，沾边 {len(part)} 个（{'、'.join(part[:6])}）" if part else "")
                        + (f"；没写到：{'、'.join(miss[:10])}。你有的就补一句具体经历，没有的别硬写" if miss else "")))
    em = list(dict.fromkeys(EMPTY.findall(flat)))
    if len(em) >= 3:
        res.append(("⚠", f"空话太多：「{'」「'.join(em[:6])}」。人人都这么写，招聘的人不会信；每个换成一件具体的事"))
    elif em:
        res.append(("·", f"「{'」「'.join(em)}」是空话，后面跟一件具体的事证明，或者删掉"))
    if not re.search(r"\d", flat) and n > 150:
        res.append(("⚠", "整篇没有一个数字：做了多少、带了几个人、提升了多少，写一两个真实的数字更可信"))
    bg = list(dict.fromkeys(BEG.findall(flat)))
    if bg:
        res.append(("⚠", f"「{'」「'.join(bg)}」姿态太低或太客套，平平常常说「希望有机会面谈」就好"))
    for pat, name in PRIVATE:
        m = re.search(pat, flat)
        if m:
            res.append(("·", f"写了{name}（「{m[0]}」），和岗位无关，可以不写" if name != "薪资要求" else
                        "求职信里写了薪资要求，一般等对方问再说，或者写在简历的求职意向里"))
    if len(BRAG.findall(flat)) >= 2:
        res.append(("·", f"「精通」写了 {len(BRAG.findall(flat))} 次，面试会被追着问，没把握的换成「熟练使用」"))
    sents = [s for s in re.split(r"[。！？!?\n]", text) if s.strip()]
    if len(sents) >= 6 and sum(1 for s in sents if re.match(r"\s*(?:我|本人)", s)) / len(sents) > 0.6:
        res.append(("·", "大多数句子用「我」「本人」开头，读着像流水账，换几句从事情和结果说起"))
    if company:
        others = []
        for m in ORG.finditer(text):
            name = ORG_SKIP.sub("", re.split(r"[的在于到去入聘是了和与给对向从欢爱过家贵该本个这那叫]", m[1])[-1])
            full = name + m[2]
            if len(name) < 2 or name in company or company in full or len(bigr(name) & bigr(company)) / len(bigr(name)) >= 0.5:
                continue
            others.append(full)
        if others:
            res.append(("⚠", f"写了「{'」「'.join(dict.fromkeys(others[:4]))}」，和要投的「{company}」对不上，是不是投上一家时留下的？"
                              "如果是你实习或工作过的单位就不用管"))
        if kind == "求职信" and company not in text and not re.search(r"贵公司|贵司|贵单位|贵校|贵院|贵行", flat):
            res.append(("·", f"没写「{company}」，招聘的人看不出这封信是专门写给他们的"))
    if job:
        for m in JOB.finditer(text):
            j = m[1]
            if j not in job and job not in j and len(bigr(j) & bigr(job)) / len(bigr(j)) < 0.5:
                res.append(("⚠", f"写的是应聘「{j}」，和要投的「{job}」对不上"))
        if job not in text and not any(job in m[1] or m[1] in job for m in JOB.finditer(text)):
            res.append(("·", f"文中没写岗位名「{job}」，开头说清楚应聘哪个岗位"))
    order = {"✘": 0, "⚠": 1}
    return sorted(res, key=lambda x: order.get(x[0], 2))


def count(s):
    s = re.sub(r"\s+", "", s)
    ascii_n = sum(1 for c in s if ord(c) < 128)
    return len(s) - ascii_n + (ascii_n + 1) // 2


# ---------- 出稿 ----------

FKEYS = {"姓名": "name", "名字": "name", "学校": "school", "院校": "school", "专业": "major", "学历": "degree", "毕业": "grad",
         "毕业时间": "grad", "电话": "phone", "手机": "phone", "邮箱": "email", "经历": "exp", "实习": "exp", "项目": "exp",
         "工作": "exp", "技能": "skills", "证书": "certs", "为什么": "why", "原因": "why", "打算": "plan", "来源": "source",
         "公司": "company", "岗位": "job", "职位": "job"}


def parse_facts(text):
    f = {"exp": []}
    cur = None
    for l in text.splitlines():
        m = re.match(r"\s*([一-鿿]{2,4})\s*[:：]\s*(.*)$", l)
        if m and m[1] in FKEYS:
            cur = FKEYS[m[1]]
            v = m[2].strip()
            if cur == "exp":
                if v:
                    f["exp"].append(v)
            else:
                f[cur] = v
        elif cur == "exp" and clean_line(l):
            f["exp"].append(clean_line(l))
    return f


def rank_exps(exps, kws):
    hard = [(k, kd) for k, kd, _ in kws if kd not in ("学历", "年限")]
    scored = []
    for i, e in enumerate(exps):
        hit = [k for k, kd in hard if covered(k, kd, e) is True]
        scored.append((-len(hit), -bool(re.search(r"\d", e)), i, e, hit))
    return [(e, hit) for *_, e, hit in sorted(scored)]


def sent(e):
    e = e.strip().rstrip("。；;，,.")
    return e if re.search(r"\d", e) else e + "，【结果是什么，有数字写数字】"


def build(f, kws):
    g = lambda k, hint: f.get(k) or f"【{hint}】"
    name, school, major, degree = g("name", "姓名"), g("school", "学校"), g("major", "专业"), f.get("degree", "")
    job, company = g("job", "岗位名"), g("company", "公司名")
    exps = rank_exps(f["exp"], kws) or [("【和岗位最相关的一段经历：在哪、做了什么、结果怎样】", [])]
    skills = "、".join(x for x in (f.get("skills"), f.get("certs")) if x)
    why = f.get("why") or "【为什么想来这家公司、这个岗位，说一个具体的原因】"
    subject = f"应聘{job}-{name}-{school}{degree}"
    grad = f"，{f['grad']}毕业" if f.get("grad") else ""
    letter = [f"尊敬的{company}招聘负责人：",
              f"您好！我是{name}，{school}{major}专业{degree}{grad}。在{f.get('source') or '招聘网站'}上看到贵公司招聘{job}，想应聘这个岗位。",
              "看了岗位要求，我有这几段相关的经历："]
    nums = "一二三"
    for i, (e, _) in enumerate(exps[:3]):
        letter.append(f"{nums[i]}是{sent(e)}。")
    if f.get("skills"):
        letter.append(f"另外，我会{f['skills']}" + (f"，有{f['certs']}" if f.get("certs") else "") + "。")
    elif f.get("certs"):
        letter.append(f"另外，我有{f['certs']}。")
    letter.append(why.rstrip("。") + "。")
    contact = "，".join(x for x in (f"电话 {f['phone']}" if f.get("phone") else "", f"邮箱 {f['email']}" if f.get("email") else "") if x) or "【手机号、邮箱】"
    letter.append(f"简历在附件里。我的{contact}，方便的时候随时联系我，期待有机会面谈。")
    sign = ["此致", "敬礼", "", name, "{0.year}年{0.month}月{0.day}日".format(dt.date.today())]
    one = [f"面试官好，我叫{name}，{school}{major}专业{degree}。",
           f"我想用一分钟说两件和{job}有关的事。"]
    for i, (e, _) in enumerate(exps[:2]):
        one.append(f"第{nums[i]}，{sent(e)}。")
    if skills:
        one.append(f"我会{skills.split('、')[0] if len(skills) > 30 else skills}。")
    one.append(f"我想来{company}，是因为{why.rstrip('。')}。谢谢各位面试官。")
    three = [f"各位面试官好，我叫{name}，{school}{major}专业{degree}{grad}，今天应聘的是{job}。我从三个方面介绍自己。",
             "第一，和这个岗位有关的经历。"]
    for i, (e, _) in enumerate(exps[:3]):
        three.append(f"{'第一段' if i == 0 else '第二段' if i == 1 else '还有'}，{e.rstrip('。；;，,.')}。"
                     "【展开说：当时的情况、你具体做了什么、结果怎样，各一两句】")
    three.append("第二，技能和证书。" + (f"我会{skills}，" if skills else "【会用的工具、证书】，") + "【举一个用它做过的事】。")
    three.append(f"第三，为什么来、来了怎么做。{why.rstrip('。')}。" + (f"{f['plan'].rstrip('。')}。" if f.get("plan") else "【入职后头三个月打算怎么做】。"))
    three.append("以上是我的介绍，谢谢各位面试官。")
    table = []
    for k, kd, src in kws:
        mine = [e for e, hit in exps if k in hit]
        if kd == "学历":
            mine = [f"{school}{degree}".strip()] if f.get("degree") else []
        elif kd == "专业" and f.get("major"):
            mine = [f"{f['major']}专业"]
        table.append((k, kd, src, "；".join(mine)[:80], covered(k, kd, "\n".join(letter + three))))
    return subject, letter, sign, one, three, table


def _doc():
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    d = Document()
    s = d.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin = s.right_margin = Cm(2.6)
    s.top_margin, s.bottom_margin = Cm(2.6), Cm(2.4)
    for name, font, size in (("Normal", "宋体", 12), ("Heading 1", "黑体", 16), ("Heading 2", "黑体", 13)):
        st = d.styles[name]
        st.font.name, st.font.size = "Times New Roman", Pt(size)
        st.font.color.rgb = None
        st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
    d.styles["Normal"].paragraph_format.line_spacing = 1.5
    return d


def add_par(d, text, indent=True, align=None, size=None, color=None):
    from docx.enum.text import WD_COLOR_INDEX
    from docx.shared import Pt, RGBColor
    q = d.add_paragraph()
    if indent:
        q.paragraph_format.first_line_indent = Pt(24)
    q.paragraph_format.space_after = Pt(0)
    if align is not None:
        q.alignment = align
    for part in re.split(r"(【[^】]*】)", text):
        if not part:
            continue
        r = q.add_run(part)
        if part.startswith("【"):
            r.font.highlight_color = WD_COLOR_INDEX.YELLOW
        if size:
            r.font.size = Pt(size)
        if color:
            r.font.color.rgb = RGBColor.from_string(color)
    return q


def write_docx(out, subject, letter, sign, one, three, table):
    from docx.enum.text import WD_BREAK
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt
    d = _doc()
    d.add_heading("求职信", level=1).alignment = 1
    add_par(d, f"邮件主题：{subject}", indent=False, size=10.5, color="666666")
    add_par(d, letter[0], indent=False)
    for p in letter[1:]:
        add_par(d, p)
    for s in sign:
        add_par(d, s, indent=s in ("此致",), align=None if s in ("此致", "敬礼", "") else 2)
    d.paragraphs[-1].add_run().add_break(WD_BREAK.PAGE)
    for title, body in (("1 分钟自我介绍", one), ("3 分钟自我介绍", three)):
        n = count("".join(body))
        d.add_heading(title, level=1)
        add_par(d, f"{n} 字，正常语速大约 {round(n / SPEED * 60)} 秒；黄色的地方换成自己的话，背熟后对着计时器说两遍", indent=False, size=10.5, color="666666")
        for p in body:
            add_par(d, p)
    d.paragraphs[-1].add_run().add_break(WD_BREAK.PAGE)
    d.add_heading("岗位要求对照表", level=1)
    add_par(d, "左边是从岗位要求里挑出来的条件，右边是你的经历里对得上的；「没写到」的，有相关经历就补进求职信，没有就别硬写，面试时诚实说在学。",
             indent=False, size=10.5, color="666666")
    t = d.add_table(rows=1, cols=4)
    t.style = "Table Grid"
    t.autofit = False
    for c, h in zip(t.rows[0].cells, ("岗位要求", "类别", "我对得上的经历", "求职信里")):
        c.text = h
        c.paragraphs[0].runs[0].font.bold = True
    for k, kd, src, mine, cov in table:
        row = t.add_row().cells
        row[0].text, row[1].text, row[2].text = k, kd, mine or ("—" if kd != "素质" else "用一件具体的事说明，别只写这个词")
        row[3].text = "不用写这个词" if kd == "素质" else "写到了" if cov is True else "沾边" if cov == "part" else "没写到"
        if cov is not True and kd != "素质":
            sh = OxmlElement("w:shd")
            sh.set(qn("w:val"), "clear")
            sh.set(qn("w:fill"), "FFF4D6")
            row[3]._tc.get_or_add_tcPr().append(sh)
    from docx.shared import Cm
    for i, w in enumerate((4.2, 1.6, 7.8, 2.2)):
        t.columns[i].width = Cm(w)
    for row in t.rows:
        for c, w in zip(row.cells, (4.2, 1.6, 7.8, 2.2)):
            c.width = Cm(w)
            for p in c.paragraphs:
                p.paragraph_format.line_spacing = 1.15
                for r in p.runs:
                    r.font.size = Pt(10.5)
    d.save(str(out))


# ---------- 命令 ----------

SAMPLE_JD = """数据运营专员
岗位职责：
1. 负责店铺日常数据的整理和分析，每周出运营周报；
2. 跟进活动效果，给出优化建议；
任职要求：
1. 本科及以上学历，统计学、数学、电子商务等相关专业；
2. 熟练使用 Excel（数据透视表、VLOOKUP），会 SQL 者优先；
3. 有电商或数据分析实习经验；
4. 逻辑清晰，有责任心，沟通能力强。
"""
SAMPLE_FACTS = """姓名：张晓
学校：星河大学
专业：统计学
学历：本科
毕业：2027 年 6 月
电话：13800001234
公司：青禾电商
岗位：数据运营专员
来源：学校就业网
经历：在一家服装网店做了 3 个月运营实习，用 Excel 数据透视表做每周销售周报，把出报表的时间从半天缩到 1 小时
经历：课程项目里用 SQL 分析 2 万条订单数据，找出复购率最高的 3 类商品，报告得了全班第一
经历：当过学院学生会宣传部部长，带 6 个人做公众号
技能：Excel、SQL、Python 基础
证书：英语六级、计算机二级
为什么：我在实习时发现每个数字背后都有能改的地方，青禾的店铺做得很细，我想在这里把数据运营做扎实
"""
SAMPLE_LETTER = """尊敬的HR：
您好！百忙之中打扰您，不胜感激。我是星河大学的应届毕业生，性格开朗，吃苦耐劳，学习能力强，有团队合作精神，抗压能力强。
我非常希望能够应聘贵公司的新媒体编辑岗位，一直很喜欢蓝鲸科技有限公司的产品。
本人精通 Excel，精通 PPT，在校期间认真负责，积极向上。本人身高 165cm，未婚。
求求您给我一个机会，无论什么岗位都可以，我一定会好好干的。
此致
敬礼
【姓名】
"""


def read_any(a, need="求职信或自我介绍"):
    if getattr(a, "text", None):
        return a.text.replace("\\n", "\n"), None
    if not a.file:
        raise hk.UserError(f"给一个{need}文件（txt / md / Word），或者用 --text 直接贴")
    f = hk.need_file(a.file, *TEXT_EXT)
    return hk.read_text(f), f


def load_jd(p):
    if not p:
        return None
    f = Path(p).expanduser()
    if f.exists():
        return hk.read_text(hk.need_file(str(f), *TEXT_EXT))
    if len(p) > 20:
        return p.replace("\\n", "\n")
    raise hk.UserError(f"找不到岗位要求文件：{p}（也可以把岗位要求的文字直接放在 --jd 后面）")


def cmd_sample(a):
    base = Path(a.out).expanduser() if a.out else Path.cwd()
    outs = []
    for name, text in (("示例岗位要求.txt", SAMPLE_JD), ("示例经历.txt", SAMPLE_FACTS), ("示例求职信.txt", SAMPLE_LETTER)):
        o = hk.new_path(base / name)
        o.write_text(text, encoding="utf-8")
        outs.append(o)
    print(f"已存：{outs[0]}（岗位要求）\n已存：{outs[1]}（自己的经历，一行一项）\n已存：{outs[2]}（故意写了空话、低姿态、公司名岗位名对不上、无关信息）")
    print(f"接着跑：make --facts {outs[1].name} --jd {outs[0].name}")
    print(f"　　或：check {outs[2].name} --jd {outs[0].name} --company 青禾电商 --job 数据运营专员")
    return 0


def cmd_jd(a):
    text = load_jd(a.file or a.text)
    if not text:
        raise hk.UserError("给岗位要求文件，或者用 --text 贴岗位要求")
    kws = jd_keywords(text)
    if not kws:
        print("没挑出岗位要求，确认贴的是「任职要求 / 岗位要求」那一段")
        return 0
    print(f"从岗位要求里挑出 {len(kws)} 条：")
    for kd in ("学历", "专业", "年限", "证书", "工具", "能力", "素质"):
        ks = [k for k, x, _ in kws if x == kd]
        if ks:
            print(f"  {kd}：{'、'.join(ks)}")
    print("\n求职信和自我介绍按「专业、工具、能力、证书」去对自己的经历；「素质」类（沟通、责任心）别直接写这个词，用一件事证明。")
    return 0


def cmd_make(a):
    f = parse_facts(hk.read_text(hk.need_file(a.facts, *TEXT_EXT))) if a.facts else {"exp": []}
    for k in ("name", "school", "major", "degree", "company", "job"):
        if getattr(a, k, None):
            f[k] = getattr(a, k)
    if not f.get("job"):
        raise hk.UserError("用 --job 写应聘的岗位名，或者在经历文件里写一行「岗位：……」")
    jd = load_jd(a.jd)
    kws = jd_keywords(jd) if jd else []
    subject, letter, sign, one, three, table = build(f, kws)
    safe = re.sub(r'[\\/:*?"<>|\s]+', "", f"{f.get('company', '')}{f['job']}")[:24]
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"求职信_{safe}.docx")
    write_docx(out, subject, letter, sign, one, three, table)
    print(f"邮件主题：{subject}\n")
    print("\n".join(letter + sign))
    print(f"\n1 分钟自我介绍：{count(''.join(one))} 字；3 分钟：{count(''.join(three))} 字（全文在 Word 第 2 页）")
    if kws:
        miss = [k for k, kd, _, _, cov in table if cov is not True and kd != "素质"]
        print(f"岗位要求 {len([1 for t in table if t[1] != '素质'])} 条硬条件，求职信和自我介绍没写到：{'、'.join(miss) or '没有'}（对照表在 Word 最后一页）")
    else:
        print("没给 --jd，没法对岗位要求；把招聘页面的「任职要求」存成 txt 再跑一次更准")
    if not f["exp"]:
        print("没给经历：用 --facts 给一个经历文件（sample 里有示例），一行一项，「经历：」写在哪、做了什么、结果")
    blanks = list(dict.fromkeys(re.findall(r"【([^】]+)】", "\n".join(letter + one + three))))
    if blanks:
        print(f"【】要换成自己的真实情况：{'、'.join(blanks[:8])}")
    print(f"已存：{out}")
    return 0


def cmd_check(a):
    text, f = read_any(a)
    kind = a.kind or guess_kind(text)
    jd = load_jd(a.jd)
    res = check_text(text, kind, jd, a.company, a.job, a.minutes)
    print(f"检查：{f.name if f else '贴的文字'}（按「{kind}」查，{count(text)} 字）\n")
    for lv, m in res or [("✔", "没发现明显的问题")]:
        print(f"{lv} {m}")
    if not jd:
        print("\n加 --jd 岗位要求.txt 可以查岗位要求写到了几条；加 --company、--job 查公司名、岗位名有没有写错。")
    print("\n只查常见的写法问题，经历和数字是否属实由你自己负责；不保证拿到面试。")
    return 0


def doctor():
    import docx
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="cl.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="出示例岗位要求、经历和一封写得有问题的求职信")
    c.add_argument("--out", help="放到哪个文件夹")
    c = s.add_parser("jd", help="从岗位要求里挑出要对的条件")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c = s.add_parser("make", help="出求职信、1 分钟和 3 分钟自我介绍、岗位要求对照表（Word）")
    c.add_argument("--facts", help="自己的经历文件（一行一项：姓名：/学校：/经历：…）")
    c.add_argument("--jd", help="岗位要求文件，或者直接贴文字")
    for k, h in (("name", "姓名"), ("school", "学校"), ("major", "专业"), ("degree", "学历"), ("company", "公司名"), ("job", "岗位名")):
        c.add_argument(f"--{k}", help=h)
    c.add_argument("--out")
    c = s.add_parser("check", help="检查求职信或自我介绍")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--kind", choices=("求职信", "自我介绍"))
    c.add_argument("--jd", help="岗位要求文件，或者直接贴文字")
    c.add_argument("--company", help="要投的公司名")
    c.add_argument("--job", help="要投的岗位名")
    c.add_argument("--minutes", type=int, choices=(1, 2, 3, 5), help="自我介绍要求几分钟")
    return hk.run(p, {"sample": cmd_sample, "jd": cmd_jd, "make": cmd_make, "check": cmd_check}, argv)


if __name__ == "__main__":
    sys.exit(main())
