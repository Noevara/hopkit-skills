"""辞职信、离职申请、感谢信：读信（标题、称呼、正文、此致敬礼、落款），核对提前期、最后工作日、交接、落款日期、抱怨的话、套话。"""
from __future__ import annotations

import datetime as dt
import re

import hk_route as hk

WEEK = "一二三四五六日"
DATE_RE = re.compile(r"(\d{4})\s*[年.\-/]\s*(\d{1,2})\s*[月.\-/]\s*(\d{1,2})\s*日?")
CN_DATE = re.compile(r"([〇零一二三四五六七八九]{4})年([一二三四五六七八九十]{1,3})月([一二三四五六七八九十]{1,3})日")
MD_RE = re.compile(r"(?<![\d年.\-/])(\d{1,2})\s*月\s*(\d{1,2})\s*日")
PLACE = re.compile(r"×{2,}|[xX]{2,}|_{3,}|某某|（(?:姓名|名字|部门|公司|单位|日期|时间|职位|医院|科室)）|【[^】]{1,10}】")
QUIT = re.compile(r"辞职|辞去|离职|解除劳动合同|解除劳动关系|不再续签|终止劳动合同")
LAST = re.compile(r"最后(一个)?工作日|最后一天|离职日期|离职时间|工作到|工作至|正式离职|离开公司|办理离职|于.{0,14}离职|至.{0,14}止")
HANDOVER = re.compile(r"交接|移交|交给|对接人|接手")
THANKS = re.compile(r"感谢|谢谢|感激|感恩")
AGREE = re.compile(r"协商|商量|商定|沟通|同意|批准|约定")
NOW = re.compile(r"即日起|即日离职|立即离职|马上离职|今天(就)?离职|明天(就)?不来|当天离职")
PROBATION = re.compile(r"试用期")
PROBATION_DONE = re.compile(r"试用期(已|已经)?(满|结束|过了)|已(经)?转正|转正(以后|后)")
COMPLAIN = ("不公平", "压榨", "克扣", "画饼", "PUA", "受够", "忍无可忍", "恶心", "垃圾", "奇葩", "甩锅", "没前途", "混日子",
            "小人", "排挤", "穿小鞋", "勾心斗角", "能力不行", "瞎指挥", "无能", "抠门", "太抠", "工资太低", "钱太少", "累死",
            "996", "加班太多", "天天加班", "不把人当人", "看不到希望", "失望透顶", "寒心", "欺负")
OWED = re.compile(r"拖欠(工资|薪水|薪资)|欠薪|没(有)?(缴|交)社保|不(缴|交)社保|未(依法)?(缴纳|缴)社(会)?保(险)?|不发工资|工资.{0,4}没发")
GIFT = re.compile(r"红包|礼金|购物卡|礼品卡|送礼|塞钱|转账")
THANK_CLICHE = ("妙手回春", "华佗再世", "救死扶伤", "医者仁心", "白衣天使", "无私奉献", "兢兢业业", "默默奉献", "呕心沥血",
                "春风化雨", "桃李满天下", "感激之情无以言表", "千言万语", "无以言表", "无法用语言表达", "再生父母", "恩重如山",
                "德艺双馨", "爱岗敬业", "辛勤的园丁", "人类灵魂的工程师")
WHO = re.compile(r"患者|病人|家属|家长|学生|学员|员工|客户|业主|住户|租户|村民|居民|顾客|乘客|毕业生|校友|\d+床")
ANCHOR = re.compile(r"\d|[一二三四五六七八九十]+[月日号点天]|「[^」]{2,}」|“[^”]{2,}”|手术|住院|出院|期间|那天|那次|当天|当时|深夜|半夜|那年|上学期|这学期|开学|考试|作业|搬家|找到|送回|帮我|帮我们|陪我|教我|替我")
SIGN_HEAD = re.compile(r"^(申请人|辞职人|离职人|签名|署名|姓名|本人|感谢人|写信人|患者家属|患者|家属|学生家长|家长|学生|员工)[：:]")


def cn_num(s):
    d = {"〇": 0, "零": 0, "一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
    if "十" in s:
        a, _, b = s.partition("十")
        return (d.get(a, 1) if a else 1) * 10 + (d.get(b, 0) if b else 0)
    return int("".join(str(d[c]) for c in s))


def parse_date(s):
    """2026-12-08 / 2026年12月8日 / 二〇二六年十二月八日 -> date；不是日期返回 None"""
    m = DATE_RE.search(s)
    try:
        if m:
            return dt.date(int(m[1]), int(m[2]), int(m[3]))
        m = CN_DATE.search(s)
        if m:
            return dt.date(cn_num(m[1]), cn_num(m[2]), cn_num(m[3]))
    except ValueError:
        return None
    return None


def need_date(s, what="日期"):
    d = parse_date(s or "")
    if not d:
        raise hk.UserError(f"{what}写成 2026-12-08 或 2026年12月8日")
    return d


def fmt(d):
    return f"{d.year}年{d.month}月{d.day}日（星期{WEEK[d.weekday()]}）"


def dates_in(s, year=None):
    """一句话里的日期：完整日期，或者只写月日（按落款年份补；比落款早就算下一年）"""
    out = []
    for m in DATE_RE.finditer(s):
        d = parse_date(m[0])
        if d:
            out.append((m.start(), d))
    for m in CN_DATE.finditer(s):
        d = parse_date(m[0])
        if d:
            out.append((m.start(), d))
    if year:
        taken = [(m.start(), m.end()) for m in DATE_RE.finditer(s)]
        for m in MD_RE.finditer(s):
            if any(a <= m.start() < b for a, b in taken):
                continue
            try:
                d = dt.date(year.year, int(m[1]), int(m[2]))
            except ValueError:
                continue
            if d < year - dt.timedelta(days=15):
                try:
                    d = dt.date(year.year + 1, d.month, d.day)
                except ValueError:
                    continue
            out.append((m.start(), d))
    return [d for _, d in sorted(out, key=lambda x: x[0])]


def role(x):
    if re.fullmatch(r"此致[，,。]?", x):
        return "zhi"
    if re.fullmatch(r"敬礼[！!。]?", x):
        return "li"
    if re.fullmatch(r"此致[，,]?\s*敬礼[！!。]?", x):
        return "zhili"
    if SIGN_HEAD.match(x) or (parse_date(x) and len(x) <= 24 and not re.search(r"[，。]", x)):
        return "sign"
    return "body"


class Letter:
    def __init__(self, text, name=""):
        self.name = name
        lines = [re.sub(r"^#+\s*", "", x.strip()) for x in text.splitlines()]
        lines = [x for x in lines if x]
        if not lines:
            raise hk.UserError("文件是空的")
        self.title = ""
        if len(lines[0]) <= 20 and not re.search(r"[。，：:！？]", lines[0]):
            self.title, lines = lines[0], lines[1:]
        self.call = ""
        if lines and len(lines[0]) <= 40 and re.search(r"[：:]$", lines[0]) and not re.search(r"[。！？]", lines[0]):
            self.call, lines = lines[0], lines[1:]
        roles = [role(x) for x in lines]
        # 末尾几行短的、没句号的算落款（署名、部门）
        k = len(lines)
        while k > 0 and (roles[k - 1] in ("sign", "zhi", "li", "zhili") or
                         (len(lines[k - 1]) <= 24 and not re.search(r"[。！？，；]", lines[k - 1]) and len(lines) - k < 4)):
            k -= 1
        self.lines = lines
        self.paras = [x for x, r in zip(lines[:k], roles[:k]) if r == "body"]
        self.tail = lines[k:]
        self.zhi = any(r in ("zhi", "zhili") for r in roles)
        self.li = any(r in ("li", "zhili") for r in roles)
        self.sign = [x for x in self.tail if role(x) not in ("zhi", "li", "zhili") and not parse_date(x)]
        ds = [parse_date(x) for x in self.tail if parse_date(x)]
        self.date = ds[-1] if ds else None
        self.kind = kind_of(self.title, self.body)

    @property
    def body(self):
        return "\n".join(self.paras)


def kind_of(title, body):
    if re.search(r"感谢信|表扬信", title):
        return "感谢信"
    if re.search(r"辞职|离职|辞呈", title) or QUIT.search(body):
        return "辞职信"
    if THANKS.search(title + body):
        return "感谢信"
    return "辞职信"


def chars(s):
    return len(re.sub(r"\s", "", s))


def notice_days(text, probation=None):
    """正式员工 30 天，试用期 3 天"""
    if probation is None:
        probation = bool(PROBATION.search(text)) and not PROBATION_DONE.search(text)
    return (3 if probation else 30), probation


def last_day(e):
    """正文里写的最后工作日"""
    for s in re.split(r"[。；！？\n]", e.body):
        if LAST.search(s):
            ds = dates_in(s, e.date)
            if ds:
                return ds[-1], s.strip()
    return None, ""


def check(e, submit=None, last=None, probation=None, today=None):
    out = []
    if e.kind == "辞职信":
        return check_quit(e, submit, last, probation, today), e.kind
    return check_thanks(e), e.kind


def common(e, out, max_len):
    n = chars(e.body)
    ph = sorted({m[0] for m in PLACE.finditer("\n".join([e.title, e.call] + e.lines))})
    if ph:
        out.append(("✘", f"还有没填的地方：{'、'.join(ph[:5])}", ""))
    if n > max_len:
        out.append(("提醒", f"正文 {n} 字，有点长", f"{'辞职信' if max_len < 1000 else '感谢信'}一般 {max_len // 2}～{max_len} 字，挑要紧的说"))
    if e.paras and not (e.zhi and e.li) and len(e.paras) >= 2:
        out.append(("提醒", "没有「此致 敬礼」", "正文后另起一行空两格写「此致」，再下一行顶格写「敬礼！」（离职系统里的申请可以不写）"))


def check_quit(e, submit=None, last=None, probation=None, today=None):
    out = []
    t = e.body
    if not e.title:
        out.append(("提醒", "没有标题", "第一行写「辞职信」「辞职申请」或「离职申请」"))
    if not e.call:
        out.append(("提醒", "没有称呼", "开头顶格写「尊敬的××经理：」或「尊敬的公司领导：」"))
    if not QUIT.search(t + e.title):
        out.append(("✘", "没写清楚要辞职", "写明「我因……申请辞去××岗位的工作」，不然算不上书面通知"))
    sub = submit or e.date
    if not e.date:
        out.append(("✘", "没有落款日期", "通知期从递交那天算；写上日期，留一份签收的复印件，或者用工作邮件发一份留痕"))
    if not e.sign:
        out.append(("✘", "没有署名", "落款写部门和姓名"))
    days, prob = notice_days(t + e.title, probation)
    ld, sent = (last, "") if last else last_day(e)
    if not ld:
        if sub:
            need = sub + dt.timedelta(days=days)
            out.append(("提醒", "没写最后工作日", f"写上「最后工作日拟定为 {need.year}年{need.month}月{need.day}日」；"
                        f"{'试用期' if prob else '正式员工'}提前 {days} 天，{sub.month}月{sub.day}日递交，最早 {fmt(need)}"))
        else:
            out.append(("提醒", "没写最后工作日", "写上「最后工作日拟定为 ×年×月×日」"))
    elif sub:
        gap = (ld - sub).days
        if gap <= 0:
            out.append(("✘", f"最后工作日 {fmt(ld)} 不晚于递交日 {fmt(sub)}", "日期写错了，核对一下"))
        elif gap < days:
            need = sub + dt.timedelta(days=days)
            who = "试用期提前 3 天" if prob else "正式员工提前 30 天"
            if AGREE.search(t):
                out.append(("提醒", f"递交后 {gap} 天就走，比法定的{who}少 {days - gap} 天",
                            f"写了协商，要拿到部门负责人签字同意；不同意就按 {fmt(need)} 走"))
            else:
                out.append(("✘", f"递交后 {gap} 天就走，{who}书面通知，最早 {fmt(need)}",
                            "要早走先和领导商量，信里写「经与部门协商」，并请领导签字同意"))
        if ld.weekday() >= 5:
            out.append(("提醒", f"最后工作日 {fmt(ld)} 是周末", "改成前一个工作日，或者问清楚公司怎么算；法定节假日自己再核对"))
    if NOW.search(t) and not AGREE.search(t) and not prob:
        out.append(("提醒", "写了马上 / 即日离职", "正式员工要提前 30 天书面通知，当天走要公司同意"))
    if not HANDOVER.search(t):
        out.append(("提醒", "没提工作交接", "写一句「离职前会把手上的××工作整理好，交接给××」，交接清单可以另附"))
    if not THANKS.search(t):
        out.append(("提醒", "没有感谢的话", "加一两句感谢领导、同事这段时间的帮助，好聚好散"))
    bad = [w for w in COMPLAIN if w in t]
    if bad:
        out.append(("提醒", f"有抱怨的话：{'、'.join(bad[:6])}", "辞职信会留在人事档案里、可能被转给别人看，离职原因写「个人发展」「家庭原因」就够了；有意见当面谈"))
    if OWED.search(t):
        out.append(("提醒", "提到欠薪或没缴社保", "公司有这些情况，可以按《劳动合同法》第三十八条书面通知解除、不用等 30 天，还能要经济补偿；"
                    "这种信要写明原因和法条，先打 12333 或找律师问清楚，别写成普通辞职信"))
    if sub and today and (today - sub).days > 3:
        out.append(("提醒", f"落款 {fmt(sub)} 是几天前了", "递交那天的日期才算数，交之前改成当天"))
    common(e, out, 800)
    return out


def check_thanks(e):
    out = []
    t = e.body
    if not e.title:
        out.append(("提醒", "没有标题", "第一行写「感谢信」"))
    if not e.call:
        out.append(("提醒", "没有称呼", "开头顶格写感谢谁：「尊敬的××医院××科全体医护人员：」「敬爱的××老师：」"))
    if not ANCHOR.search(t):
        out.append(("✘", "没写具体的事", "写清楚哪天、什么事、谁做了什么、帮了你什么；空夸不如一件实事"))
    elif len(ANCHOR.findall(t)) < 3 and chars(t) > 200:
        out.append(("提醒", "具体的事写得少", "多写一两个细节：时间、人名、说过的话、做过的事"))
    hit = [c for c in THANK_CLICHE if c in t]
    hit = [c for c in hit if not any(c != o and c in o for o in hit)]
    if len(hit) >= 3:
        out.append(("提醒", f"套话多：{'、'.join(hit[:6])}", "留一两个，其余换成具体做了什么"))
    if GIFT.search(t):
        out.append(("提醒", "提到红包、礼物、转账", "医院、学校、单位一般不许收，写进感谢信反而给对方添麻烦，删掉"))
    if not WHO.search(t + "".join(e.sign)) and not e.sign:
        out.append(("提醒", "看不出你是谁", "落款写清楚身份：「××床患者 ××的家属」「××班 ××的家长」"))
    if not e.sign:
        out.append(("提醒", "没有署名", "落款写身份和姓名"))
    if not e.date:
        out.append(("提醒", "没有落款日期", "最后一行写日期"))
    common(e, out, 1200)
    return out
