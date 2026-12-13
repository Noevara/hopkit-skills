"""倡议书·通知：读文章（标题、称呼、正文、落款），核对格式、日期和星期、放假天数和调休、停水停电通知的时间范围、倡议事项、强制和处罚的说法、物业停水停电催费、身份证号、占位符。"""
from __future__ import annotations

import datetime as dt
import re

import hk_route as hk

WEEK = "一二三四五六日"
CN_NUM = {"一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}
PLACE = re.compile(r"×{2,}|[xX]{2,}|_{3,}|某某|【[^】]{1,12}】|（(?:单位|姓名|名称|日期|时间|地点|电话|联系人)）|\((?:单位|姓名|日期|时间|电话)\)|TODO", re.I)
DATE_ANY = re.compile(r"(?:(\d{4})\s*年\s*)?(\d{1,2})\s*月\s*(\d{1,2})\s*[日号]|(\d{4})\s*[-./]\s*(\d{1,2})\s*[-./]\s*(\d{1,2})(?!\d)")
WEEK_AFTER = re.compile(r"^\s*[（(]?\s*(?:星期|周|礼拜)([一二三四五六日天])\s*[)）]?")
RANGE_TAIL = re.compile(r"^\s*[（(]?\s*(?:(?:星期|周|礼拜)[一二三四五六日天])?\s*[)）]?\s*(?:[上下]午|晚上|早上|凌晨|中午)?\s*(?:\d{1,2}[:：]\d{2}|\d{1,2}\s*[点时])?\s*"
                        r"(?:至|到|～|~|—{1,2}|-)\s*(?:(\d{1,2})\s*月\s*)?(\d{1,2})\s*[日号]")
TIME_RANGE = re.compile(r"(?<!\d)(\d{1,2})[:：](\d{2})\s*(?:至|到|～|~|—{1,2}|-)\s*(次日|第二天)?\s*(\d{1,2})[:：](\d{2})")
CALL_OK = re.compile(r"[：:]$")
SIGN_BAD = re.compile(r"[。！？；;：:，,]")
KINDS = (("倡议书", r"倡议"), ("告知书", r"告知书"), ("温馨提示", r"温馨提示|温馨提醒"), ("通知", r"通知|通告|公告|启事"))


def chars(s):
    return len(re.sub(r"\s", "", s or ""))


def han(s):
    return len(re.findall(r"[一-鿿]", s or ""))


def sentences(t):
    return [s.strip() for s in re.split(r"[。！？；\n]", t or "") if s.strip()]


def is_date_line(x):
    return bool(DATE_ANY.search(x)) and len(x) <= 24 and not re.search(r"[，。：:]", x)


class Doc:
    def __init__(self, text, name=""):
        self.name = name
        lines = [re.sub(r"^#+\s*", "", x.strip()) for x in (text or "").splitlines()]
        lines = [x for x in lines if x]
        if not lines:
            raise hk.UserError("文件是空的")
        self.title = ""
        if len(lines[0]) <= 36 and not re.search(r"[。，：:！？]", lines[0]):
            self.title, lines = lines[0], lines[1:]
        self.call = ""
        if lines and len(lines[0]) <= 40 and CALL_OK.search(lines[0]) and not re.search(r"[。！？]", lines[0]):
            self.call, lines = lines[0], lines[1:]
        k = len(lines)
        while k > 0 and len(lines) - k < 4 and (is_date_line(lines[k - 1]) or
                                                 (len(lines[k - 1]) <= 30 and not SIGN_BAD.search(lines[k - 1]))):
            k -= 1
        self.paras = lines[:k]
        self.tail = lines[k:]
        self.date = next((x for x in reversed(self.tail) if is_date_line(x)), "")
        self.sign = [x for x in self.tail if x != self.date]
        self.kind = kind_of(self.title, self.call, self.body)
        self.sub = sub_of(self)

    @property
    def body(self):
        return "\n".join(self.paras)

    @property
    def text(self):
        return "\n".join([self.title, self.call] + self.paras + self.tail)


def kind_of(title, call, body):
    for k, pat in KINDS:
        if re.search(pat, title):
            return k
    for k, pat in KINDS:
        if re.search(pat, body[:150]):
            return k
    return "通知"


def sub_of(e):
    t = e.title + "\n" + e.body
    if e.kind == "倡议书":
        return ""
    if re.search(r"停(?:水|电|气|暖)|暂停供(?:水|电|气|暖)|断水|断电|计划停|检修.{0,8}(?:水|电|燃气)", t):
        return "停水停电"
    if re.search(r"放假|假期安排|寒假|暑假|节假日安排", t):
        return "放假"
    if "家长" in e.call + e.title or re.search(r"^各位家长|^亲爱的家长", e.call):
        return "家长"
    if re.search(r"会议|开会|讲座|培训|活动|比赛|报名|体检|演练", t):
        return "会议活动"
    return ""


# ---------------------------------------------------------------- 日期

def sign_day(e):
    m = DATE_ANY.search(e.date or "")
    if not m:
        return None
    y, mo, d = (m[1], m[2], m[3]) if m[2] else (m[4], m[5], m[6])
    if not y:
        return None
    try:
        return dt.date(int(y), int(mo), int(d))
    except ValueError:
        return None


def guess_year(mo, d, base):
    """没写年份的日期：按落款日期（没有就今天）推，比落款早两个月以上算下一年"""
    y = base.year
    try:
        x = dt.date(y, mo, d)
    except ValueError:
        return y
    if (base - x).days > 60:
        return y + 1
    return y


def dates(text, base):
    """找出文中的日期：[(原文, date 或 None, 文中星期, 是否写了年份, 位置)]，日期区间的后半截也算"""
    out = []
    for m in DATE_ANY.finditer(text):
        if m[2]:
            y, mo, d, has_y = m[1], int(m[2]), int(m[3]), bool(m[1])
        else:
            y, mo, d, has_y = m[4], int(m[5]), int(m[6]), True
        yy = int(y) if y else guess_year(mo, d, base)
        try:
            day = dt.date(yy, mo, d)
        except ValueError:
            day = None
        w = WEEK_AFTER.match(text[m.end():])
        out.append((m[0] + (w[0] if w else ""), day, (w[1].replace("天", "日") if w else ""), has_y, m.start(), (yy, mo, d)))
        r = RANGE_TAIL.match(text[m.end():])
        if r and not r[1] and day:
            d2 = int(r[2])
            pos = m.end() + r.end()
            w2 = WEEK_AFTER.match(text[pos:])
            try:
                day2 = dt.date(yy, mo, d2)
            except ValueError:
                day2 = None
            out.append((f"{d2}日" + (w2[0] if w2 else ""), day2, (w2[1].replace("天", "日") if w2 else ""), has_y, pos - len(r[2]) - 1, (yy, mo, d2)))
    return out


def ranges(text, base):
    """日期区间：[(起, 止, 原文, 后面跟的话)]"""
    out = []
    for m in DATE_ANY.finditer(text):
        r = RANGE_TAIL.match(text[m.end():])
        if not r:
            continue
        if m[2]:
            y, mo, d = m[1], int(m[2]), int(m[3])
        else:
            y, mo, d = m[4], int(m[5]), int(m[6])
        yy = int(y) if y else guess_year(mo, d, base)
        mo2 = int(r[1]) if r[1] else mo
        yy2 = yy + 1 if mo2 < mo else yy
        try:
            a, b = dt.date(yy, mo, d), dt.date(yy2, mo2, int(r[2]))
        except ValueError:
            continue
        end = m.end() + r.end()
        out.append((a, b, text[m.start():end], text[end:end + 40]))
    return out


def holiday(d):
    """(名字, 是不是调休上班)；查不到返回 None"""
    try:
        from lunar_python.util import HolidayUtil
        h = HolidayUtil.getHoliday(d.year, d.month, d.day)
        if h:
            return h.getName(), bool(h.isWork())
    except Exception:  # noqa: BLE001
        pass
    return None


def has_year_table(y):
    try:
        from lunar_python.util import HolidayUtil
        return bool(HolidayUtil.getHolidays(y))
    except Exception:  # noqa: BLE001
        return False


def day_text(d):
    return f"{d.year} 年 {d.month} 月 {d.day} 日（星期{WEEK[d.weekday()]}）"


def cn_int(s):
    if s.isdigit():
        return int(s)
    if s in CN_NUM:
        return CN_NUM[s]
    m = re.fullmatch(r"([一二两三四五六七八九])?十([一二三四五六七八九])?", s)
    if m:
        return (CN_NUM[m[1]] if m[1] else 1) * 10 + (CN_NUM[m[2]] if m[2] else 0)
    return None


# ---------------------------------------------------------------- 核对

def items(t):
    return re.findall(r"(?m)^\s*(?:[一二三四五六七八九十]+[、.．]|\d+[、.．)）]|[（(][一二三四五六七八九十\d]+[)）]|[-*•])\s*(.+)$", t)


def check(e, today=None):
    out = []
    today = today or dt.date.today()
    k, t, allt = e.kind, e.body, e.text
    n = chars(t)
    base = sign_day(e) or today
    # 格式
    if not e.title:
        out.append(("提醒", "没有标题", f"第一行居中写标题，比如「关于……的{k if k != '温馨提示' else '通知'}」"))
    elif e.title.strip() in ("通知", "倡议书", "告知书", "公告") and n > 80:
        out.append(("提醒", f"标题只写了「{e.title.strip()}」", f"写成「关于……的{e.title.strip()}」，看的人不用读正文就知道是什么事"))
    if not e.call and k not in ("温馨提示",):
        who = {"倡议书": "全体同学：", "告知书": "尊敬的业主："}.get(k, "各位居民：")
        out.append(("提醒", "没有称呼", f"标题下面顶格写给谁看，比如「{who}」"))
    if not e.sign:
        out.append(("✘" if k in ("通知", "告知书") else "提醒", "没有落款单位", "文末靠右写发文的单位或部门（全称）"))
    if not e.date:
        out.append(("✘" if k in ("通知", "告知书") else "提醒", "没有落款日期", "单位下面写「2026 年 12 月 1 日」，年份写全"))
    elif not sign_day(e):
        out.append(("提醒", f"落款日期「{e.date}」没写年份", "落款日期年份要写全"))
    # 日期和星期
    bad_w, bad_d, past = [], [], []
    sd = sign_day(e)
    for raw, day, w, has_y, pos, ymd in dates(allt, base):
        if day is None:
            bad_d.append(f"「{raw}」（{ymd[1]} 月没有 {ymd[2]} 日）")
            continue
        if w and WEEK[day.weekday()] != w:
            bad_w.append(f"「{raw}」是星期{WEEK[day.weekday()]}" + ("" if has_y else f"（按 {day.year} 年算）"))
        if sd and day < sd and raw not in e.date and (sd - day).days <= 60 and k != "倡议书":
            past.append(raw)
    if bad_d:
        out.append(("✘", f"日期不存在：{'、'.join(bad_d[:3])}", "核对月份和日子"))
    if bad_w:
        out.append(("✘", f"日期和星期对不上：{'、'.join(bad_w[:3])}", "照日历改；用 dates 命令能列出每天是星期几"))
    if past:
        out.append(("提醒", f"有日期在落款日期之前：{'、'.join(past[:3])}", "通知说的是以后的事，核对是不是写错了月份或者落款日期"))
    for m in TIME_RANGE.finditer(t):
        a, b = int(m[1]) * 60 + int(m[2]), int(m[4]) * 60 + int(m[5])
        if int(m[1]) > 24 or int(m[4]) > 24 or int(m[2]) > 59 or int(m[5]) > 59:
            out.append(("✘", f"时间「{m[0]}」不对", "核对钟点"))
        elif b <= a and not m[3]:
            out.append(("提醒", f"时间「{m[0]}」结束比开始早", "跨夜的写「次日」，不然核对一下"))
    # 各类要点
    if k == "倡议书":
        its = items(t)
        if not its:
            out.append(("✘", "没写倡议大家做什么", "分条写「一、……」「二、……」，每条一件具体能做的事"))
        elif len(its) < 2:
            out.append(("提醒", "倡议事项只有一条", "一般写三到五条，每条一件具体能做的事"))
        else:
            vague = [x for x in its if re.search(r"积极|自觉|努力|争做|弘扬|树立|增强|提高.{0,4}意识|发扬", x)
                     and not re.search(r"\d|每[天周次餐顿人]|随手|打包|带走|自带|带上|关[灯掉好上]|拔掉|少用|不用|不买|不点|不剩|不乱|按量|半份|小份|"
                                       r"步行|骑车|公交|分类|捡起|放回|排队|轮流|签名|报名|捐|参加|关注|下载|收看|清理|整理|打扫", x)]
            if len(vague) * 2 > len(its):
                out.append(("提醒", f"倡议事项大多是口号：「{vague[0][:16]}」", "换成具体动作，比如「打饭按量取，吃不完的打包」「下楼随手关灯」"))
        if not re.search(r"近来|近期|目前|当前|随着|据统计|据了解|每年|每天|每到|为了|为进一步|最近|发现|调查", t[:max(120, n // 3)]):
            out.append(("提醒", "开头没说为什么发这份倡议", "第一段写背景：发现了什么问题、为什么要大家一起做"))
        if not re.search(r"让我们|行动起来|携手|一起|从我做起|从现在做起|共同|齐心|人人|大家都", t[-150:]):
            out.append(("提醒", "结尾没有号召", "最后一段写「让我们从现在做起……」这样的号召"))
        hit = list(dict.fromkeys(re.findall(r"必须|一律|严禁|罚款|处罚|扣分|通报批评|纳入考核|追究责任|否则", t)))
        if hit:
            out.append(("提醒", f"倡议书里有强制、处罚的说法：{'、'.join(hit[:4])}", "倡议是号召大家自愿做，写成强制和处罚就不是倡议了；真要强制，发通知或者规定"))
    else:
        has_time = bool(dates(t, base)) or bool(re.search(r"\d{1,2}[:：]\d{2}|\d{1,2}\s*[点时]|明天|今天|本周|下周|即日起|即日|今晚|今日", t))
        if not has_time and k in ("通知", "告知书"):
            out.append(("✘" if e.sub in ("停水停电", "放假", "会议活动") else "提醒", "没写时间", "写清楚哪天、几点开始、几点结束"))
        if e.sub == "停水停电":
            if not TIME_RANGE.search(t) and not re.search(r"\d{1,2}\s*[点时].{0,12}(?:至|到)", t):
                out.append(("✘", "没写停的起止时间", "写成「12 月 5 日（星期六）8:00 至 18:00」，什么时候恢复也写上"))
            if not re.search(r"\d+\s*(?:号楼|栋|幢|单元|号)|小区|片区|区域|范围|路|街|全楼|全部", t):
                out.append(("提醒", "没写影响范围", "写清楚哪几栋楼、哪些单元、哪个片区"))
            if not re.search(r"因|由于|检修|维修|改造|施工|抢修|清洗|更换|升级", t):
                out.append(("提醒", "没写原因", "一句话说为什么停：管道检修、水箱清洗、线路改造"))
            if not re.search(r"储水|备水|蓄水|存水|提前.{0,6}(?:准备|充电|存)|关好|关闭.{0,4}(?:阀门|水龙头|电器|开关)|拔掉|切断", t):
                out.append(("提醒", "没写居民要提前做什么", "提醒提前储水、关好水龙头和电器开关，来水后先放一会儿浑水"))
        if e.sub == "放假":
            out += holiday_issues(t, base)
            if not re.search(r"上班|上课|返校|开学|复工|正常", t):
                out.append(("提醒", "没写什么时候上班（上课、返校）", "放假通知要写清楚哪天恢复上班或返校"))
        if (e.sub == "会议活动" or re.search(r"会议|开会|家长会|讲座|培训|演练|体检", e.title)) and not re.search(r"地点|会议室|报告厅|礼堂|教室|操场|大厅|线上|腾讯会议|钉钉|飞书|地址|楼\d|\d+\s*(?:室|楼)|在[一-鿿]{2,10}(?:举行|召开|进行)", t):
            out.append(("✘", "没写地点", "写清楚在哪儿；线上会议写平台和会议号"))
        if e.sub == "家长" and re.search(r"收费|缴费|交费|费用|元/人|元每人|班费|资料费", t):
            out.append(("提醒", "通知里有收费", "写清楚收费依据、每人多少、用途、是不是自愿；按当地教育部门的收费规定，不属于学校该收的别收"))
        if e.sub in ("停水停电", "家长", "") and not re.search(r"电话|热线|联系|咨询|微信|手机|客服", t) and k != "倡议书" and n > 60:
            out.append(("提醒", "没留联系方式", "写上联系人和电话，有问题能找到人"))
        if re.search(r"后果自负", t):
            out.append(("提醒", "写了「后果自负」", "语气生硬，也没有法律效力；改成说明会有什么影响、请大家配合"))
        if re.search(r"罚款|罚\s*\d+\s*元", t) and re.search(r"物业|业委会|小区|学校|班级|公司", e.title + "".join(e.sign) + t[:100]):
            out.append(("提醒", "通知里写了罚款", "罚款要有法律依据，物业、学校一般没有罚款权；公司罚款要写进已公示的规章制度"))
        if re.search(r"(?:欠费|未交|未缴|拖欠).{0,20}(?:停水|停电|断水|断电|停止供)|(?:停水|停电|断水|断电).{0,12}(?:催缴|催交|直到交)", t):
            out.append(("✘", "用停水停电催交费用", "民法典第九百四十四条：物业不能用停止供水、供电、供热、供燃气的方式催交物业费"))
        lim = 400 if k == "温馨提示" else 1500
        if n > lim:
            out.append(("提醒", f"正文 {n} 字，有点长", "通知要一眼看清：时间、事项、要做什么放前面，客套话删掉"))
    # 通用
    if re.search(r"(?<!\d)\d{17}[\dXx](?!\d)", allt):
        out.append(("✘", "里面有身份证号", "张贴、群发的通知不要公示身份证号；名单只写姓名（或姓 + 房号）"))
    phones = re.findall(r"(?<![\d-])1\d{9,11}(?![\d-])", allt)
    badp = [p for p in phones if len(p) != 11]
    if badp:
        out.append(("提醒", f"手机号位数不对：{badp[0]}", "手机号是 11 位"))
    sents = [s for s in sentences(t) if han(s) >= 8]
    dup = sorted({s for s in sents if sents.count(s) > 1})
    if dup:
        out.append(("提醒", f"有句子重复：「{dup[0][:20]}」", "删掉一处"))
    ph = sorted({m[0] for m in PLACE.finditer(allt)})
    if ph:
        out.append(("✘", f"还有没填的地方：{'、'.join(ph[:5])}", ""))
    if re.search(r"待定|另行通知", t) and e.sub in ("停水停电", "会议活动"):
        out.append(("提醒", "有「待定」「另行通知」", "能定的先定下来；定不了就写什么时候、在哪儿另行通知"))
    return out


def holiday_issues(t, base):
    out = []
    rs = [r for r in ranges(t, base) if re.search(r"放假|休息|休假|放", r[3][:12] + r[2])]
    if not rs:
        rs = [r for r in ranges(t, base)]
    if not rs:
        out.append(("✘", "没写放假的起止日期", "写成「1 月 1 日（星期五）至 1 月 3 日（星期日）放假，共 3 天」"))
        return out
    a, b, raw, after = rs[0]
    days = (b - a).days + 1
    m = re.search(r"共\s*(\d+|[一二两三四五六七八九十]+)\s*天", t[t.find(raw):t.find(raw) + len(raw) + 30] if raw in t else "")
    if m:
        said = cn_int(m[1])
        if said and said != days:
            out.append(("✘", f"「{raw}」是 {days} 天，文里写「共 {m[1]} 天」", "核对起止日期和天数"))
    if days > 0 and has_year_table(a.year):
        span = [a + dt.timedelta(i) for i in range(days)]
        hs = [holiday(d) for d in span]
        names = {h[0] for h in hs if h and not h[1]}
        if names:
            nm = next(iter(names))
            off = [d for d in (a + dt.timedelta(i) for i in range(-10, days + 10)) if (holiday(d) or ("", True))[0] == nm and not holiday(d)[1]]
            work = [d for d in (a + dt.timedelta(i) for i in range(-20, days + 20)) if (holiday(d) or ("", False))[0] == nm and holiday(d)[1]]
            if off and (off[0] != a or off[-1] != b):
                out.append(("提醒", f"国家公布的{nm}放假是 {day_text(off[0])} 至 {day_text(off[-1])}，共 {len(off)} 天；这里写的是 {a.month} 月 {a.day} 日至 {b.month} 月 {b.day} 日",
                            "单位自己多放、少放可以，核对是不是写错了；以国务院办公厅当年通知为准"))
            said = {(d.month, d.day) for d in (x[1] for x in dates(t, base)) if d}
            miss = [d for d in work if (d.month, d.day) not in said]
            if work and miss:
                out.append(("提醒", f"{nm}有调休上班：{'、'.join(f'{d.month} 月 {d.day} 日（星期{WEEK[d.weekday()]}）' for d in work)}，通知里没提",
                            "写一句「X 月 X 日（星期六）正常上班（上课）」"))
            for d in (x[1] for x in dates(t, base)):
                if d and re.search(rf"{d.month}\s*月\s*{d.day}\s*日[^。；\n]{{0,12}}(?:上班|上课)", t):
                    h = holiday(d)
                    if d.weekday() >= 5 and not (h and h[1]):
                        out.append(("提醒", f"{day_text(d)}写了上班，国家安排里这天不是调休上班日", "核对一下调休的日期"))
    return out


def outline(kind, words):
    if kind == "倡议书":
        parts = [("标题", 0, "「关于……的倡议书」或者「……倡议书」，居中"),
                 ("称呼", 0, "倡议的对象，顶格，比如「全体同学：」「广大市民朋友们：」"),
                 ("背景", .25, "为什么发这份倡议：发现了什么问题、有什么数据或身边的例子"),
                 ("倡议事项", .55, "分条写三到五条，每条一件具体能做的事，别写空口号"),
                 ("号召", .20, "「让我们从现在做起……」，一两句"),
                 ("落款", 0, "倡议单位（或倡议人）、日期，靠右")]
    else:
        parts = [("标题", 0, "「关于……的通知」，居中"),
                 ("称呼", 0, "通知谁，顶格，比如「各位居民：」「各位家长：」"),
                 ("缘由", .15, "一句话说为什么发：因为什么、根据什么"),
                 ("事项", .60, "时间（日期 + 星期 + 钟点）、地点、范围、对象、要做什么，分条写"),
                 ("要求和提醒", .15, "需要大家提前准备什么、注意什么"),
                 ("联系方式", .10, "联系人、电话"),
                 ("落款", 0, "发文单位全称、日期，靠右")]
    return [(name, round(words * r / 10) * 10, tip) for name, r, tip in parts]
