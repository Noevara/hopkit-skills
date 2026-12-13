"""节日海报：找节日和节气的日期、农历、放假安排，挑配色和图案，核对海报文字（广告法极限词、清明和公祭日不说快乐不搞促销、国旗国徽、促销没写时间）。"""
from __future__ import annotations

import datetime as dt
import re

import hk_route as hk

WEEK = "一二三四五六日"
JIEQI = ("立春", "雨水", "惊蛰", "春分", "清明", "谷雨", "立夏", "小满", "芒种", "夏至", "小暑", "大暑",
         "立秋", "处暑", "白露", "秋分", "寒露", "霜降", "立冬", "小雪", "大雪", "冬至", "小寒", "大寒")
JIEQI_LINE = {
    "立春": "东风解冻，春始于此", "雨水": "好雨知时节", "惊蛰": "春雷响，万物长", "春分": "昼夜平分，春色正好",
    "清明": "清明时节，慎终追远", "谷雨": "雨生百谷", "立夏": "夏日初长", "小满": "小满未满，刚刚好",
    "芒种": "忙收忙种，不负农时", "夏至": "日长之至，夏意正浓", "小暑": "温风至，盛夏始", "大暑": "大暑到，防暑降温",
    "立秋": "秋意初起", "处暑": "暑气至此而止", "白露": "露凝而白，秋意渐浓", "秋分": "昼夜均，寒暑平",
    "寒露": "露气寒冷，将凝结也", "霜降": "气肃而凝，露结为霜", "立冬": "冬日伊始，添衣保暖", "小雪": "小雪至，天渐寒",
    "大雪": "瑞雪兆丰年", "冬至": "冬至大如年", "小寒": "小寒时节，注意保暖", "大寒": "大寒过后又一年",
}
ALIAS = {"元旦": "元旦节", "新年": "元旦节", "过年": "春节", "新春": "春节", "大年三十": "除夕", "年三十": "除夕", "元宵": "元宵节",
         "正月十五": "元宵节", "三八": "妇女节", "女神节": "妇女节", "三八妇女节": "妇女节", "五一": "劳动节", "劳动节": "劳动节",
         "五四": "青年节", "六一": "儿童节", "端午": "端午节", "七夕": "七夕节", "中秋": "中秋节", "国庆": "国庆节", "十一": "国庆节",
         "重阳": "重阳节", "腊八": "腊八节", "圣诞": "圣诞节", "龙抬头": "龙头节", "二月二": "龙头节", "建党": "建党节",
         "建军": "建军节", "教师": "教师节", "母亲": "母亲节", "父亲": "父亲节", "情人": "情人节", "315": "消费者权益日",
         "3·15": "消费者权益日", "公祭日": "国家公祭日", "小年": "小年", "清明节": "清明", "冬至节": "冬至"}
SHOW = {"元旦节": "元旦", "龙头节": "龙抬头", "消费者权益日": "3·15", "七夕节": "七夕", "妇女节": "妇女节"}
LINE = {
    "元旦节": "新年快乐，万事顺遂", "春节": "新春快乐，万事顺意", "除夕": "辞旧迎新，阖家团圆", "元宵节": "月圆人团圆",
    "情人节": "爱在每一天", "妇女节": "致敬每一位她", "龙头节": "二月二，龙抬头", "植树节": "种下一棵树，留住一片绿",
    "消费者权益日": "放心消费，诚信经营", "劳动节": "致敬每一位劳动者", "青年节": "青春正当时", "母亲节": "妈妈，节日快乐",
    "儿童节": "六一快乐，童心不老", "端午节": "端午安康", "父亲节": "爸爸，节日快乐", "建党节": "不忘初心，牢记使命",
    "建军节": "致敬最可爱的人", "七夕节": "七夕快乐，爱意常在", "教师节": "老师，您辛苦了", "中秋节": "月圆人团圆，中秋快乐",
    "国庆节": "国庆快乐，山河锦绣", "重阳节": "九九重阳，敬老爱老", "腊八节": "腊八粥香，年味渐浓", "小年": "小年到，年味浓",
    "平安夜": "平安夜，平安喜乐", "圣诞节": "圣诞快乐", "感恩节": "感恩有你", "国家公祭日": "勿忘国耻，吾辈自强",
}
SOLEMN = {"清明", "国家公祭日"}
OFFICIAL = ("元旦节", "春节", "清明", "劳动节", "端午节", "中秋节", "国庆节")
EXTREME = (r"(全网|全国|全球|行业|业内|史上|全平台|同类)(第一|最)",
           r"最(好|佳|强|优|全|权威|专业|有效|便宜|低价|低|先进|划算|好用|好吃|好看|实惠|舒服|耐用|安全)",
           r"唯一|顶级|极致|国家级|万能|绝无仅有|史无前例",
           r"100\s*[%％]\s*(有效|成功|保证|纯|天然|无添加)",
           r"首家|独家|王牌|NO\.?\s?1\b|TOP\s?1\b|第一品牌|全网最低|史上最低|零风险|无副作用|假一赔万|驰名商标|质量免检|特供|专供")
PROMO = r"折|优惠|特价|促销|满减|满\d+减|秒杀|抢购|下单|立减|红包|领券|大促|清仓|买一送一|第二件|到手价|拼团|团购"
PLACE = re.compile(r"×{2,}|[xX]{3,}|_{3,}|某某|【[^】]{0,12}】|TODO|待补充", re.I)


def norm(name):
    n = (name or "").strip().replace("快乐", "")
    n = ALIAS.get(n, n)
    if n.endswith("节") and n[:-1] in JIEQI:
        n = n[:-1]
    return n


def week(d):
    return f"星期{WEEK[d.weekday()]}"


def lunar_text(d):
    from lunar_python import Solar
    lu = Solar.fromYmd(d.year, d.month, d.day).getLunar()
    return f"农历{lu.getMonthInChinese()}月{lu.getDayInChinese()}"


def names_on(d):
    from lunar_python import Solar
    s = Solar.fromYmd(d.year, d.month, d.day)
    lu = s.getLunar()
    out = list(s.getFestivals()) + list(lu.getFestivals())
    if lu.getJieQi() in JIEQI:
        out.append(lu.getJieQi())
    if lu.getMonth() == 12 and lu.getDay() == 23:
        out.append("小年")
    if d.month == 12 and d.day == 13:
        out.append("国家公祭日")
    return out


def find(name, start=None, year=None):
    """下一次（或某一年）的日期"""
    n = norm(name)
    start = dt.date(year, 1, 1) if year else (start or dt.date.today())
    for i in range(400):
        d = start + dt.timedelta(i)
        if year and d.year != year:
            break
        if n in names_on(d):
            return n, d
    raise hk.UserError(f"没找到「{name}」：写节日名（春节、中秋、端午、国庆、元旦、母亲节、教师节……）或者节气（立春、冬至……）；days 命令能看接下来有哪些")


def upcoming(start, days):
    out = []
    for i in range(days):
        d = start + dt.timedelta(i)
        for n in names_on(d):
            if n in ("全国中小学生安全教育日", "全民国防教育日", "世界住房日", "全国助残日", "愚人节", "万圣节前夜", "万圣节"):
                continue
            out.append((d, n))
    return out


def holiday(name, d):
    """国家放假安排：(放假的日子, 调休上班的日子)；没有返回 None"""
    try:
        from lunar_python.util import HolidayUtil
    except Exception:  # noqa: BLE001
        return None
    key = {"元旦节": "元旦节", "春节": "春节", "除夕": "春节", "清明": "清明节", "劳动节": "劳动节", "端午节": "端午节",
           "中秋节": "中秋节", "国庆节": "国庆节"}.get(name)
    if not key:
        return None
    hs = [h for h in HolidayUtil.getHolidays(d.year) if h.getName() == key]
    if d.month == 12 and key == "元旦节":
        hs = [h for h in HolidayUtil.getHolidays(d.year + 1) if h.getName() == key]
    if not hs:
        return None
    off = sorted(dt.date.fromisoformat(h.getDay()) for h in hs if not h.isWork())
    work = sorted(dt.date.fromisoformat(h.getDay()) for h in hs if h.isWork())
    return off, work


def holiday_lines(name, d):
    h = holiday(name, d)
    if not h or not h[0]:
        return []
    off, work = h
    a, b = off[0], off[-1]
    tail = f"{b.day}日" if a.month == b.month else f"{b.month}月{b.day}日"
    span = f"{a.month}月{a.day}日（{week(a)}）" + ("" if a == b else f"至{tail}（{week(b)}）")
    lines = [f"放假：{span}，共{len(off)}天"]
    if work:
        lines.append("调休上班：" + "、".join(f"{x.month}月{x.day}日（{week(x)}）" for x in work))
    return lines


def has_table(y):
    try:
        from lunar_python.util import HolidayUtil
        return bool(HolidayUtil.getHolidays(y))
    except Exception:  # noqa: BLE001
        return False


# ---------------------------------------------------------------- 配色、图案

THEMES = {
    "红": {"bg": ("#C8161D", "#8E0E15"), "fg": "#F6DFA4", "sub": "#F8E7BE", "acc": "#F2D18B"},
    "夜": {"bg": ("#1B2A49", "#0C1424"), "fg": "#F3D9A4", "sub": "#DDE3EE", "acc": "#F3D9A4"},
    "粽": {"bg": ("#2E6B4F", "#163A2A"), "fg": "#F4F1DE", "sub": "#E2EBDD", "acc": "#E9C46A"},
    "粉": {"bg": ("#FDE2E8", "#F3A9BC"), "fg": "#8A1F45", "sub": "#6B2A40", "acc": "#D94F70"},
    "暖": {"bg": ("#FFF6E5", "#FFD9A8"), "fg": "#8D3B12", "sub": "#5C3A21", "acc": "#E07A2E"},
    "蓝": {"bg": ("#EAF2FA", "#BCD3EA"), "fg": "#1F3A5F", "sub": "#30475E", "acc": "#3A6EA5"},
    "金秋": {"bg": ("#F6E7C8", "#DDA75E"), "fg": "#6B3A0E", "sub": "#5A3B1C", "acc": "#A8541A"},
    "圣诞": {"bg": ("#1E5631", "#0E2E1A"), "fg": "#F6E7C1", "sub": "#E8F0E0", "acc": "#D7263D"},
    "童趣": {"bg": ("#FFF5C2", "#FFD166"), "fg": "#D1495B", "sub": "#4A3B2A", "acc": "#00798C"},
    "素": {"bg": ("#EEF1EC", "#CBD6C8"), "fg": "#2F4A3A", "sub": "#3E4E43", "acc": "#6B8A74"},
    "黑": {"bg": ("#2A2A2A", "#111111"), "fg": "#E6E6E6", "sub": "#C8C8C8", "acc": "#9A9A9A"},
    "春": {"bg": ("#EEF7E8", "#BFE0AE"), "fg": "#2F6B2F", "sub": "#35513A", "acc": "#6FA35B"},
    "夏": {"bg": ("#E3F5F7", "#9FD8E0"), "fg": "#0F5F6B", "sub": "#24474D", "acc": "#F2A541"},
    "秋": {"bg": ("#FBEBD3", "#EFB679"), "fg": "#8A3E0D", "sub": "#5E3517", "acc": "#C4621D"},
    "冬": {"bg": ("#F1F5F9", "#C7D6E6"), "fg": "#24476B", "sub": "#334B63", "acc": "#6C8EB3"},
    "白": {"bg": ("#FFFFFF", "#F1F1F1"), "fg": "#222222", "sub": "#444444", "acc": "#C8161D"},
}
FEST_THEME = {
    "元旦节": ("红", "sun"), "春节": ("红", "lantern"), "除夕": ("红", "lantern"), "元宵节": ("红", "lantern"), "小年": ("红", "lantern"),
    "腊八节": ("暖", "dots"), "情人节": ("粉", "heart"), "七夕节": ("夜", "heart"), "妇女节": ("粉", "heart"), "母亲节": ("粉", "heart"),
    "龙头节": ("春", "hill"), "植树节": ("春", "hill"), "消费者权益日": ("蓝", "dots"), "劳动节": ("暖", "sun"), "青年节": ("暖", "sun"),
    "儿童节": ("童趣", "dots"), "端午节": ("粽", "hill"), "父亲节": ("蓝", "hill"), "建党节": ("红", "sun"), "建军节": ("红", "sun"),
    "教师节": ("暖", "dots"), "中秋节": ("夜", "moon"), "国庆节": ("红", "sun"), "重阳节": ("金秋", "hill"),
    "感恩节": ("金秋", "dots"), "平安夜": ("圣诞", "snow"), "圣诞节": ("圣诞", "snow"), "清明": ("素", "hill"), "国家公祭日": ("黑", ""),
}
SEASON = ("春", "夏", "秋", "冬")


def theme_of(name):
    if name in FEST_THEME:
        return FEST_THEME[name]
    if name in JIEQI:
        s = SEASON[JIEQI.index(name) // 6]
        return s, {"春": "hill", "夏": "sun", "秋": "hill", "冬": "snow"}[s]
    return "白", "dots"


def default_line(name):
    return LINE.get(name) or JIEQI_LINE.get(name, "")


# ---------------------------------------------------------------- 核对

def extreme(t):
    hits = []
    for pat in EXTREME:
        hits += [m[0] for m in re.finditer(pat, t, re.I)]
    hits = list(dict.fromkeys(hits))
    return [h for h in hits if not any(h != o and h in o for o in hits)]


def check(name, texts, given=None, real=None, has_qr=False):
    out = []
    t = "\n".join(x for x in texts if x)
    if given and real and given != real:
        out.append(("✘", f"{SHOW.get(name, name)}是 {real.year} 年 {real.month} 月 {real.day} 日（{week(real)}），写的是 {given.month} 月 {given.day} 日", "照日历改"))
    hit = extreme(t)
    if hit:
        out.append(("✘", f"有极限词：{'、'.join(hit[:6])}", "广告法不许说最、第一、顶级、全网最低、国家级；换成具体的说法"))
    if name in SOLEMN:
        if "快乐" in t:
            out.append(("✘", f"{name}写了「快乐」", "清明是祭扫、缅怀的日子，公祭日是悼念遇难同胞，写「安康」「缅怀」「勿忘」"))
        if re.search(PROMO, t):
            out.append(("✘" if name == "国家公祭日" else "提醒", f"{name}海报里有促销", "这天不适合借势营销，商家发海报只写缅怀、提醒的话"))
    if name == "端午节" and re.search(r"端午.{0,2}快乐", t):
        out.append(("提醒", "写了「端午快乐」", "不少人觉得端午说「安康」更合适，看受众决定"))
    if re.search(r"国旗|国徽|党徽|军旗|军徽|国歌", t):
        out.append(("提醒", "提到了国旗、国徽这类", "广告里不能用国旗、国歌、国徽、军旗、军歌、军徽（广告法第九条）；党政机关、学校的宣传海报按规定用"))
    if re.search(r"(?:军人|警察|医生|老师)(?:专享|免单|半价)", t) and name in ("建军节",):
        out.append(("提醒", "有军人专享优惠", "写清楚凭什么证件、哪天有效"))
    if re.search(PROMO, t) and name not in SOLEMN:
        if not re.search(r"\d{1,2}\s*[月./]\s*\d{1,2}|\d{1,2}\s*日|即日起|截至|截止|当天|当日|期间|限\s*\d|仅限", t):
            out.append(("提醒", "有优惠但没写活动时间", "写清楚哪天到哪天、怎么参加，不然容易被说成虚假宣传"))
        if re.search(r"原价|划线价|门市价", t):
            out.append(("提醒", "写了原价", "原价要是活动前 7 天内真的成交过的价格（明码标价和禁止价格欺诈规定）"))
    if re.search(r"(?:前|限)\s*\d+\s*名|限量", t) and not re.search(r"送完即止|售完即止|赠完为止|以.{0,6}为准", t):
        out.append(("提醒", "写了限量、前几名", "补一句「数量有限，送完即止」，并且说话算数"))
    long = [x for x in texts if x and len(re.sub(r"\s", "", x)) > 36]
    if long:
        out.append(("提醒", f"有一行字太多：「{long[0][:16]}…」", "海报一眼看完：主标题 2–6 个字，文案一句，信息放底下"))
    if re.search(PROMO + r"|到店|门店|下单", t) and not has_qr and not re.search(r"电话|地址|微信|门店|店址|\d{3,4}-?\d{7,8}|1\d{10}", t):
        out.append(("提醒", "有活动但没留联系方式", "底部写店名、地址或电话，或者加二维码（--qr）"))
    ph = sorted({m[0] for m in PLACE.finditer(t)})
    if ph:
        out.append(("✘", f"还有没填的地方：{'、'.join(ph[:5])}", ""))
    return out
