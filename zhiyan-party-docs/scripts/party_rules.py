"""入党申请书、思想汇报、转正申请书：读稿、核对格式和表述，排入党时间线。"""
from __future__ import annotations

import datetime as dt
import re

import hk_route as hk

KINDS = {"申请书": "入党申请书", "汇报": "思想汇报", "转正": "转正申请书"}
GUIDE = ("马克思列宁主义", "毛泽东思想", "邓小平理论", "“三个代表”重要思想", "科学发展观", "习近平新时代中国特色社会主义思想")
NATURE = "中国共产党是中国工人阶级的先锋队，同时是中国人民和中华民族的先锋队"
PLACE = re.compile(r"×{2,}|[xX]{2,}|_{3,}|某某|（(?:姓名|名字|学院|单位|班级|日期|时间)）|【[^】]*】")
NEED = {
    "申请书": (("入党愿望", r"志愿加入中国共产党|申请加入中国共产党"),
              ("对党的认识", r"先锋队|党的宗旨|全心全意为人民服务|共产主义|党章|党的性质"),
              ("入党动机", r"为什么|动机|之所以|原因|决心|下定决心|使我|让我"),
              ("自身不足", r"不足|缺点|差距|欠缺|不够"),
              ("今后打算", r"今后|以后|将来|下一步|继续|努力")),
    "汇报": (("这段时间做了什么、学了什么", r"学习|参加|阅读|读了|听了|参与|培训"),
            ("自身不足", r"不足|缺点|差距|欠缺|不够"),
            ("今后打算", r"今后|以后|下一步|接下来|继续|努力")),
    "转正": (("申请转为正式党员", r"转为(中国共产党|中共)?正式党员|按期转正|转正"),
            ("预备期的收获", r"预备期|这一年|一年来"),
            ("自身不足", r"不足|缺点|差距|欠缺|不够"),
            ("今后打算", r"今后|以后|下一步|继续|努力")),
}
ENDING = {"申请书": r"考验|审查|批准|接受", "汇报": r"批评|帮助|指导|指正|教育", "转正": r"审查|批准|考验"}
SIGN = {"申请书": "申请人", "汇报": "汇报人", "转正": "申请人"}
MIN_LEN = {"申请书": 600, "汇报": 400, "转正": 500}
ANCHOR = re.compile(r"\d|[一二三四五六七八九十]+月|《[^》]+》|“[^”]{2,}”|第[一二三四五六七八九十\d]+[讲次期课]")


class Paper:
    def __init__(self, text, name=""):
        self.name = name
        lines = [x.strip() for x in text.splitlines()]
        lines = [re.sub(r"^#+\s*", "", x) for x in lines if x]
        if not lines:
            raise hk.UserError("文件是空的")
        self.title = lines[0] if len(lines[0]) <= 20 and not re.search(r"[。，！]", lines[0]) else ""
        self.lines = lines[1:] if self.title else lines
        self.kind = kind_of(self.title + "\n" + "\n".join(self.lines[:6]))

    @property
    def text(self):
        return "\n".join(self.lines)

    def body(self):
        """正文段：去掉称呼、此致敬礼、落款"""
        out = []
        for x in self.lines:
            if role(x) == "body":
                out.append(x)
        return out


def kind_of(head):
    if re.search(r"转正", head):
        return "转正"
    if re.search(r"思想汇报|汇报人", head):
        return "汇报"
    return "申请书"


def role(x):
    if re.fullmatch(r"(敬爱的|尊敬的|亲爱的)?.{0,12}(党组织|党支部|党委)[：:]", x):
        return "call"
    if re.fullmatch(r"此致[，,。]?", x):
        return "zhi"
    if re.fullmatch(r"敬礼[！!。]?", x):
        return "li"
    if re.fullmatch(r"此致\s*敬礼[！!]?", x):
        return "zhili"
    if re.match(r"^(申请人|汇报人|姓名|签名|本人)[：:]", x) or re.fullmatch(DATE_RE + r"\s*", x):
        return "sign"
    return "body"


DATE_RE = r"(\d{4})\s*[年.\-/]\s*(\d{1,2})\s*[月.\-/]\s*(\d{1,2})\s*日?"


def dates_in(text):
    out = []
    for m in re.finditer(DATE_RE, text):
        try:
            out.append((dt.date(int(m[1]), int(m[2]), int(m[3])), m.start()))
        except ValueError:
            pass
    return out


def parse_date(s):
    m = re.fullmatch(r"\s*" + DATE_RE + r"\s*", s or "")
    if not m:
        raise hk.UserError(f"日期写成 2026-03-10：{s}")
    return dt.date(int(m[1]), int(m[2]), int(m[3]))


def sign_date(p):
    for x in reversed(p.lines[-4:]):
        ds = dates_in(x)
        if ds and role(x) == "sign":
            return ds[0][0]
    return None


def fmt(d):
    return f"{d.year}年{d.month}月{d.day}日"


def han(text):
    return len(re.findall(r"[一-鿿]", text))


def check(p, today=None, prep_date=None):
    today = today or dt.date.today()
    out = []
    k = p.kind
    name = KINDS[k]
    if not p.title:
        out.append(("提醒", "没有标题", f"第一行居中写「{name}」"))
    elif k == "申请书" and "入党申请书" not in p.title:
        out.append(("提醒", f"标题是「{p.title}」", "一般写「入党申请书」"))
    first = p.lines[0]
    if role(first) != "call":
        out.append(("✘", "开头没有称呼", "标题下一行顶格写「敬爱的党组织：」"))
    elif not first.startswith("敬爱的党组织"):
        out.append(("提醒", f"称呼写的是「{first}」", "一般写「敬爱的党组织：」"))
    roles = [role(x) for x in p.lines]
    if "zhili" in roles:
        out.append(("提醒", "「此致敬礼」写在了一行", "「此致」单独一行、空两格，「敬礼！」另起一行顶格"))
    elif "zhi" not in roles or "li" not in roles:
        out.append(("✘", "结尾没有「此致」「敬礼！」", "正文后「此致」空两格，下一行顶格「敬礼！」"))
    elif roles.index("zhi") + 1 != roles.index("li"):
        out.append(("提醒", "「此致」和「敬礼！」之间隔了别的内容", "两行紧挨着"))
    tail = "\n".join(p.lines[-4:])
    if not re.search(r"(申请人|汇报人|姓名)[：:]\s*\S", tail):
        out.append(("✘", "没有落款", f"最后右下角写「{SIGN[k]}：姓名」，下一行写日期"))
    sd = sign_date(p)
    if not sd:
        if re.search(r"\d{4}\s*[-./]\s*\d{1,2}", tail) or not re.search(r"\d{4}\s*年", tail):
            out.append(("✘", "落款没有日期或日期格式不对", "写成「2026年3月10日」"))
    else:
        raw = [x for x in p.lines[-4:] if dates_in(x)]
        if raw and not re.search(r"\d{4}年\d{1,2}月\d{1,2}日", raw[-1]):
            out.append(("提醒", f"落款日期写成了「{raw[-1]}」", "用「2026年3月10日」这种写法"))
        if sd > today + dt.timedelta(days=30):
            out.append(("提醒", f"落款日期 {fmt(sd)} 还没到", "按实际交的那天写"))
    text = p.text
    ph = sorted({m[0] for m in PLACE.finditer(text)})
    if ph:
        out.append(("✘", f"还有没填的地方：{'、'.join(ph[:5])}", "姓名、学院、日期换成真的"))
    n = han("".join(p.body()))
    if n < MIN_LEN[k]:
        out.append(("提醒", f"正文约 {n} 字，偏短", "没有统一字数要求，支部有要求按支部的；多写自己具体的经历和想法"))
    for what, pat in NEED[k]:
        if not re.search(pat, text):
            out.append(("提醒", f"好像没写「{what}」", "这是一般都会写的部分"))
    last_body = "".join(p.body()[-2:])
    if not re.search(ENDING[k], last_body):
        out.append(("提醒", "正文最后没有请党组织考验 / 批评帮助的话",
                    {"申请书": "如「请党组织在实践中考验我」", "汇报": "如「请党组织给予批评和帮助」",
                     "转正": "如「恳请党组织审查，批准我按期转为中国共产党正式党员」"}[k]))
    out += wording(text)
    if k == "汇报":
        paras = p.body()
        if paras and not any(ANCHOR.search(x) for x in paras):
            out.append(("提醒", "通篇没有提到具体的事", "写上这段时间参加了哪次学习、读了哪本书、做了哪件事，别只写空话"))
    if k == "转正":
        out += check_prep(p, sd, prep_date)
    return out


def wording(text):
    out = []
    flat = re.sub(r"\s", "", text)
    if re.search(r"行动指南|指导思想", flat) or "邓小平理论" in flat:
        seg = re.search(r"马克思列宁主义.{0,120}?(?:作为自己的行动指南|为指导|作为行动指南|。)", flat)
        seg = seg[0] if seg else flat
        q = seg.replace("\"", "“", 1).replace("\"", "”", 1).replace("'", "“", 1).replace("'", "”", 1)
        miss = [g for g in GUIDE if g.replace("“", "").replace("”", "") not in re.sub(r"[“”\"'‘’]", "", q)]
        if miss and "邓小平理论" in seg:
            out.append(("✘", f"讲党的指导思想时少了：{'、'.join(miss)}",
                        "党章写的是「马克思列宁主义、毛泽东思想、邓小平理论、“三个代表”重要思想、科学发展观、习近平新时代中国特色社会主义思想」，少了的多半是抄了旧模板"))
        elif "三个代表" in seg and "“三个代表”" not in q:
            out.append(("提醒", "「三个代表」没加引号", "写成「“三个代表”重要思想」"))
    if "马列主义" in flat and "马克思列宁主义" not in flat:
        out.append(("提醒", "写的是「马列主义」", "正式表述是「马克思列宁主义」"))
    if re.search(r"习近平新时代中国特色社会主义(理论|思想体系)", flat):
        out.append(("提醒", "「习近平新时代中国特色社会主义思想」名称不对", "照党章原文写"))
    if "工人阶级的先锋队" in flat and "中国人民和中华民族的先锋队" not in flat:
        out.append(("提醒", "党的性质只写了「工人阶级的先锋队」", f"党章原文：「{NATURE}」"))
    old = sorted(set(re.findall(r"十[六七八九]大|十[六七八九]届[一二三四五六七]中全会", flat)))
    if old:
        out.append(("提醒", f"提到了{'、'.join(old)}",
                    "讲历史没问题；如果是讲「最近一次」，看一下是不是抄了旧模板（2022 年开的是二十大），以最新的会议为准"))
    if re.search(r"入党是为了(找工作|好找工作|考公|加分|评优)|为了以后好找工作", flat):
        out.append(("✘", "入党动机写成了为个人得到好处", "动机要写对党的认识和为人民服务的愿望"))
    return out


def check_prep(p, sd, prep_date=None):
    out = []
    flat = re.sub(r"\s", "", p.text)
    pd_ = prep_date
    if pd_ is None:
        m = re.search(DATE_RE + r"[^。]{0,40}?(预备党员|支部大会)", flat)
        if m:
            pd_ = dt.date(int(m[1]), int(m[2]), int(m[3]))
    if pd_ is None:
        out.append(("提醒", "没写哪天成为预备党员", "写一句「我于2025年12月15日经党支部大会讨论通过，成为中共预备党员，预备期一年」"))
        return out
    full = add_months(pd_, 12)
    m = re.search(r"预备期[^。]{0,30}?" + DATE_RE, flat) or re.search(DATE_RE + r"[^。]{0,8}预备期满", flat)
    if m:
        try:
            said = dt.date(*(int(m[i]) for i in (1, 2, 3)))
        except ValueError:
            said = None
        if said and said != full and said != pd_:
            out.append(("✘", f"写的预备期满是 {fmt(said)}",
                        f"{fmt(pd_)}成为预备党员，预备期一年，应该是 {fmt(full)} 期满"))
    if sd:
        if sd > full:
            out.append(("提醒", f"落款 {fmt(sd)} 已经过了预备期满（{fmt(full)}）", "转正申请一般在期满前一周左右交，抓紧和支部联系"))
        elif (full - sd).days > 31:
            out.append(("提醒", f"落款比预备期满早了 {(full - sd).days} 天", "一般在期满前一周左右交，具体听支部安排"))
    return out


def similar(a, b, n=10):
    def grams(t):
        t = "".join(re.findall(r"[一-鿿]", t))
        return {t[i:i + n] for i in range(max(len(t) - n + 1, 0))}
    ga, gb = grams(a), grams(b)
    if not ga or not gb:
        return 0.0
    return len(ga & gb) / min(len(ga), len(gb))


# ---------- 时间线 ----------

def add_months(d, n):
    y, m = divmod(d.month - 1 + n, 12)
    y, m = d.year + y, m + 1
    for day in (d.day, 30, 29, 28):
        try:
            return dt.date(y, m, day)
        except ValueError:
            continue


def plan(apply, active=None, develop=None, prep=None, birth=None, every=3, today=None):
    """返回 (阶段列表, 思想汇报列表, 问题)；阶段：(日期, 名称, 说明, 是否估计)"""
    today = today or dt.date.today()
    issues = []
    if birth:
        age18 = add_months(birth, 18 * 12)
        if apply < age18:
            issues.append(("✘", f"递交申请时还没满 18 岁（{fmt(age18)}满 18）",
                           "按《中国共产党发展党员工作细则》，年满十八岁才能申请入党"))
    st = [(apply, "递交入党申请书", "交给所在单位的党支部", False),
          (add_months(apply, 1), "党组织派人谈话", "收到申请书后一个月内", False)]
    act_est = active is None
    active = active or add_months(apply, 6)
    st.append((active, "确定为入党积极分子", "支部委员会研究决定，报上级党委备案；时间各单位不一样" + ("（这里按申请后半年估计）" if act_est else ""), act_est))
    for i in (1, 2):
        st.append((add_months(active, 6 * i), f"积极分子第 {i} 次半年考察", "党支部每半年考察一次，培养联系人谈话", act_est))
    dev_min = add_months(active, 12)
    if develop and develop < dev_min:
        issues.append(("✘", f"列为发展对象（{fmt(develop)}）离确定积极分子不到一年",
                       "细则要求经过一年以上的培养教育和考察"))
    dev_est = develop is None
    develop = develop or dev_min
    st.append((develop, "列为发展对象", "培养考察一年以上；确定两名正式党员作入党介绍人" + ("（最早）" if dev_est else ""), dev_est))
    st.append((add_months(develop, 1), "政治审查、集中培训", "培训一般不少于 3 天或 24 个学时", True))
    if prep and prep < develop:
        issues.append(("✘", "成为预备党员的日期早于列为发展对象", "核对一下日期"))
    prep_est = prep is None
    prep = prep or add_months(develop, 3)
    st.append((prep, "支部大会讨论接收为预备党员", "之前要公示（不少于 5 个工作日）、上级党委预审；预备期从支部大会通过之日算起"
               + ("（这里按列为发展对象后 3 个月估计）" if prep_est else ""), prep_est))
    full = add_months(prep, 12)
    st.append((add_months(prep, 1), "入党宣誓", "上级党委审批后组织宣誓，时间听支部安排", True))
    st.append((full - dt.timedelta(days=7), "交转正申请书", "预备期满前一周左右", prep_est))
    st.append((full, "预备期满，支部大会讨论转正", "预备期一年", prep_est))
    reps, d, i = [], add_months(apply, every), 1
    while d <= full:
        stage = "入党申请人" if d < active else "入党积极分子" if d < develop else "发展对象" if d < prep else "预备党员"
        reps.append((d, f"第 {i} 篇思想汇报", stage))
        i += 1
        d = add_months(apply, every * i)
    st.sort(key=lambda x: x[0])
    return st, reps, issues


def where(st, today):
    done = [x for x in st if x[0] <= today]
    todo = [x for x in st if x[0] > today]
    return (done[-1] if done else None), (todo[0] if todo else None)
