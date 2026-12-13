"""祝福语：读名单、节日日期和生肖、逐条核对（称呼、节日对不对、生肖年份、忌讳词、对长辈的语气、群发痕迹、字数）。"""
from __future__ import annotations

import datetime as dt
import re

import hk_route as hk

WEEK = "一二三四五六日"
SX = "鼠牛虎兔龙蛇马羊猴鸡狗猪"
# 名字 -> (类型, 参数)：solar 公历月日；lunar 农历月日；nth 第几个星期几；term 节气；eve 春节前一天
FESTS = [
    ("元旦", ("solar", 1, 1)), ("腊八", ("lunar_prev", 12, 8)), ("小年", ("lunar_prev", 12, 23)), ("除夕", ("eve",)),
    ("春节", ("lunar", 1, 1)), ("情人节", ("solar", 2, 14)), ("元宵", ("lunar", 1, 15)), ("妇女节", ("solar", 3, 8)),
    ("清明", ("term", "清明")), ("劳动节", ("solar", 5, 1)), ("母亲节", ("nth", 5, 6, 2)), ("儿童节", ("solar", 6, 1)),
    ("端午", ("lunar", 5, 5)), ("父亲节", ("nth", 6, 6, 3)), ("七夕", ("lunar", 7, 7)), ("教师节", ("solar", 9, 10)),
    ("中秋", ("lunar", 8, 15)), ("国庆", ("solar", 10, 1)), ("重阳", ("lunar", 9, 9)), ("感恩节", ("nth", 11, 3, 4)),
    ("冬至", ("term", "DONG_ZHI")), ("平安夜", ("solar", 12, 24)), ("圣诞", ("solar", 12, 25)),
]
ALIAS = {"新年": "春节", "过年": "春节", "拜年": "春节", "春节拜年": "春节", "元宵节": "元宵", "端午节": "端午", "中秋节": "中秋",
         "重阳节": "重阳", "七夕节": "七夕", "国庆节": "国庆", "圣诞节": "圣诞", "三八": "妇女节", "女神节": "妇女节",
         "五一": "劳动节", "六一": "儿童节", "十一": "国庆", "大年三十": "除夕", "生日祝福": "生日", "寿辰": "生日", "祝寿": "生日",
         "结婚": "婚礼", "新婚": "婚礼", "订婚": "婚礼", "开业大吉": "开业", "开张": "开业", "搬家": "乔迁", "乔迁之喜": "乔迁",
         "探病": "慰问", "生病": "慰问", "早日康复": "慰问", "毕业祝福": "毕业", "升学": "升学", "考试": "考试", "高考": "考试",
         "退休祝福": "退休", "满月酒": "满月", "百日": "满月", "离职": "离职", "吊唁": "吊唁", "悼念": "吊唁"}
OCCASIONS = [f for f, _ in FESTS] + ["生日", "婚礼", "满月", "开业", "乔迁", "升学", "毕业", "考试", "升职", "退休", "离职", "慰问", "吊唁"]
WORDS = {
    "元旦": ("元旦",), "春节": ("春节", "新春", "过年", "拜年", "新岁"), "除夕": ("除夕", "年夜饭", "守岁"),
    "元宵": ("元宵",), "情人节": ("情人节",), "妇女节": ("妇女节", "女神节"), "母亲节": ("母亲节",),
    "父亲节": ("父亲节",), "端午": ("端午", "粽"), "七夕": ("七夕",), "教师节": ("教师节",), "中秋": ("中秋", "月饼", "赏月"),
    "国庆": ("国庆",), "重阳": ("重阳", "登高"), "冬至": ("冬至",), "圣诞": ("圣诞",), "感恩节": ("感恩节",),
    "生日": ("生日", "寿"), "婚礼": ("新婚", "百年好合", "喜结良缘", "永结同心", "新郎", "新娘", "婚"),
}
NEW_YEAR = ("新年快乐", "新年好")  # 元旦、春节、除夕都能说
TABOO = {
    "春节": ("死", "生病", "穷", "破财", "倒霉", "亏本", "赔钱", "完蛋", "晦气"),
    "除夕": ("死", "生病", "穷", "破财", "倒霉", "亏本", "赔钱", "完蛋", "晦气"),
    "婚礼": ("离", "散", "分手", "再婚", "二婚", "前任", "重来", "破裂", "断", "死", "白头到老就够了"),
    "生日": ("送钟", "送终", "老了", "走了", "最后一", "死"),
    "开业": ("倒闭", "关门", "亏", "赔", "破产", "黄了", "倒"),
    "乔迁": ("火灾", "漏水", "拆迁", "破"),
    "满月": ("死", "病", "丑"),
}
SAD = ("快乐", "恭喜", "祝贺", "喜", "哈哈", "开心")  # 慰问、吊唁里不该有
ELDER = re.compile(r"爸|妈|父|母|爷|奶|外公|外婆|姥|公公|婆婆|岳|叔|伯|姑|姨|舅|老师|领导|长辈|上级|客户|校长|院长|导师|教授|总|局长|处长|主任|书记|师傅|阿姨")
SLANG = ("么么哒", "哈哈哈", "yyds", "YYDS", "绝绝子", "打工人", "躺平", "家人们", "冲鸭", "奥利给", "嘿嘿", "嘻嘻", "老铁", "芭比Q", "awsl", "666", "暴富")
PLACE = re.compile(r"×{2,}|[xX]{2,}|_{3,}|某某|XXX|\[[^\]]{1,8}\]|【[^】]{1,8}】|\{[^}]{1,10}\}|（(?:名字|姓名|称呼|对方)）")
EMOJI = re.compile("[\U0001F300-\U0001FAFF☀-➿]")
LIMIT = {"短信": 70, "卡片": 150, "微信": 300}


def han(s):
    return len(re.findall(r"[一-鿿]", s))


def norm_occ(x):
    x = (x or "").strip()
    x = ALIAS.get(x, x)
    if x.endswith("节") and x[:-1] in dict(FESTS):
        x = x[:-1]
    return x


def fest_date(name, year):
    from lunar_python import Lunar
    kind = dict(FESTS)[name]
    t = kind[0]
    if t == "solar":
        return dt.date(year, kind[1], kind[2])
    if t == "lunar":
        s = Lunar.fromYmd(year, kind[1], kind[2]).getSolar()
    elif t == "lunar_prev":
        s = Lunar.fromYmd(year - 1, kind[1], kind[2]).getSolar()
    elif t == "eve":
        s = Lunar.fromYmd(year, 1, 1).getSolar()
        return dt.date(s.getYear(), s.getMonth(), s.getDay()) - dt.timedelta(days=1)
    elif t == "term":
        s = Lunar.fromYmd(year, 6, 1).getJieQiTable()[kind[1]]
    else:
        d = dt.date(year, kind[1], 1)
        d += dt.timedelta(days=(kind[2] - d.weekday()) % 7)
        return d + dt.timedelta(weeks=kind[3] - 1)
    return dt.date(s.getYear(), s.getMonth(), s.getDay())


def next_date(name, today):
    for y in (today.year, today.year + 1):
        d = fest_date(name, y)
        if d >= today:
            return d, y
    return fest_date(name, today.year + 1), today.year + 1


def zodiac(year):
    from lunar_python import Lunar
    lu = Lunar.fromYmd(year, 1, 1)
    return lu.getYearShengXiao(), lu.getYearInGanZhi()


def fmt(d):
    return f"{d.year}年{d.month}月{d.day}日"


def lunar_text(d):
    from lunar_python import Solar
    lu = Solar.fromYmd(d.year, d.month, d.day).getLunar()
    return f"农历{lu.getMonthInChinese()}月{lu.getDayInChinese()}"


# ---------- 读名单 ----------

class Book:
    def __init__(self):
        self.head = {}
        self.people = []  # dict: name, rel, age, to, text


def parse(path, occasion=None, year=None, sign=None):
    f = hk.need_file(path, ".md", ".txt", ".docx", ".csv", ".xlsx")
    b = Book()
    if f.suffix.lower() in (".csv", ".xlsx"):
        rows = table_rows(f)
        if not rows:
            raise hk.UserError("表格是空的")
        head = [str(x or "").strip() for x in rows[0]]
        col = lambda *ks: next((i for i, h in enumerate(head) if any(k in h for k in ks)), None)
        ci = {"name": col("名字", "姓名", "对象", "给谁"), "rel": col("关系", "身份"), "age": col("年龄", "岁"),
              "to": col("称呼", "抬头"), "text": col("祝福", "内容", "正文")}
        if ci["name"] is None:
            raise hk.UserError("表格第一行要有「名字」列（可以再加 关系、年龄、称呼、祝福语）")
        for r in rows[1:]:
            g = lambda k: str(r[ci[k]]).strip() if ci[k] is not None and ci[k] < len(r) and r[ci[k]] is not None else ""
            if g("name"):
                b.people.append({"name": g("name"), "rel": g("rel"), "age": age_of(g("age")), "to": g("to"), "text": g("text")})
    else:
        cur = None
        for raw in hk.read_text(f).splitlines():
            x = raw.strip()
            m = re.match(r"^#{2,}\s*(.+)$", x)
            if m:
                parts = [p.strip() for p in re.split(r"[|｜]", m[1])]
                cur = {"name": parts[0], "rel": "", "age": None, "to": "", "text": ""}
                for p in parts[1:]:
                    if age_of(p) is not None:
                        cur["age"] = age_of(p)
                    elif p:
                        cur["rel"] = p
                b.people.append(cur)
                continue
            if re.match(r"^#\s", x):
                b.head.setdefault("标题", x[1:].strip()) if cur is None else None
                continue
            m = re.match(r"^(场合|节日|年份|落款|发送|样式|卡片标题|标题|日期|称呼|关系|年龄)[：:]\s*(.*)$", x)
            if m and (cur is None or m[1] in ("称呼", "关系", "年龄")):
                if cur is None:
                    b.head[m[1]] = m[2].strip()
                elif m[1] == "称呼":
                    cur["to"] = m[2].strip()
                elif m[1] == "关系":
                    cur["rel"] = m[2].strip()
                else:
                    cur["age"] = age_of(m[2])
                continue
            if cur is not None:
                cur["text"] += ("\n" if cur["text"] and x else "") + x if x else ""
        if not b.people:
            raise hk.UserError("没找到对象：每个人用「## 名字 | 关系 | 年龄」开头，下面写祝福语；运行 sample 看示例")
    if occasion:
        b.head["场合"] = occasion
    if year:
        b.head["年份"] = str(year)
    if sign:
        b.head["落款"] = sign
    b.occ = norm_occ(b.head.get("场合") or b.head.get("节日"))
    for p in b.people:
        p["text"] = p["text"].strip()
    return b


def age_of(s):
    m = re.fullmatch(r"\s*(\d{1,3})\s*(岁|周岁|虚岁)?\s*", str(s or ""))
    return int(m[1]) if m else None


def table_rows(f):
    if f.suffix.lower() == ".xlsx":
        from openpyxl import load_workbook
        ws = load_workbook(f, read_only=True, data_only=True).active
        return [list(r) for r in ws.iter_rows(values_only=True) if any(c is not None for c in r)]
    import csv
    import io
    return [r for r in csv.reader(io.StringIO(hk.read_text(f))) if any(c.strip() for c in r)]


def year_of(b, today):
    y = b.head.get("年份", "")
    m = re.search(r"\d{4}", y)
    if m:
        return int(m[0])
    if b.occ in dict(FESTS):
        return next_date(b.occ, today)[1]
    return today.year


# ---------- 核对 ----------

def check_one(p, b, today, others=()):
    out = []
    t = p["text"]
    flat = re.sub(r"\s", "", t)
    occ = b.occ
    if not flat:
        return [("✘", "还没写祝福语")]
    ph = sorted({m[0] for m in PLACE.finditer(t)})
    if ph:
        out.append(("✘", f"还有没填的地方：{'、'.join(ph[:4])}"))
    # 称呼
    keys = [k for k in (p["name"], p["to"]) if k] + ([p["name"][:1] + p["rel"]] if p["rel"] and len(p["name"]) >= 2 else [])
    keys += [p["name"][1:]] if len(p["name"]) == 3 else []
    near = flat[:10]
    nick = len(p["name"]) >= 2 and re.search(f"[老小阿]{p['name'][0]}|{p['name'][0]}[总哥姐叔姨老]", near)
    if p["name"] and not any(k and k in flat for k in keys) and not (p["rel"] and p["rel"] in flat) and not nick:
        out.append(("提醒", f"没带「{p['to'] or p['name']}」的称呼，像群发", "开头叫一声对方，再提一件你们之间的事"))
    # 节日写错
    if occ in WORDS or occ in dict(FESTS):
        mine = WORDS.get(occ, ()) + (NEW_YEAR if occ in ("元旦", "春节", "除夕") else ())
        if not any(w in flat for w in mine):
            for g, ws in WORDS.items():
                if g == occ or g in ("生日", "婚礼"):
                    continue
                hit = [w for w in ws if w in flat]
                if hit:
                    out.append(("✘", f"这次是{occ}，写的却是「{hit[0]}」", "多半是拿别的节日的模板改的"))
                    break
            if occ not in ("元旦", "春节", "除夕") and any(w in flat for w in NEW_YEAR):
                out.append(("✘", f"这次是{occ}，写的却是「新年快乐」", "换成这个节日的祝福"))
    # 生肖、年份
    if occ in ("春节", "除夕", "元宵", "小年", "腊八"):
        y = year_of(b, today)
        sx, gz = zodiac(y)
        for m in re.finditer(f"([{SX}])年", flat):
            if m[1] != sx and not re.search(f"(告别|辞别|送走|辞旧|去年){m[1]}", flat):
                out.append(("✘", f"写的是「{m[0]}」，{y} 年是{sx}年（{gz}年）", f"改成「{sx}年」"))
                break
        for m in re.finditer(r"[甲乙丙丁戊己庚辛壬癸][子丑寅卯辰巳午未申酉戌亥]年", flat):
            if m[0][:2] != gz:
                out.append(("✘", f"写的是「{m[0]}」，{y} 年是{gz}年", ""))
                break
    y = year_of(b, today)
    old = sorted({int(x) for x in re.findall(r"(?<!\d)(20\d\d)(?!\d)", flat) if int(x) < y - 1 or int(x) > y + 1})
    if old:
        out.append(("提醒", f"里面写着 {'、'.join(map(str, old))} 年", f"这次是 {y} 年，看看是不是旧模板"))
    # 忌讳
    if occ in ("慰问", "吊唁"):
        bad = [w for w in SAD if w in flat]
        bad = [w for w in bad if not any(w != o and w in o for o in bad)]
        if bad:
            out.append(("✘" if occ == "吊唁" else "提醒", f"{occ}的话里有「{'」「'.join(bad[:3])}」", "这种场合不说喜庆的词"))
    for w in TABOO.get(occ, ()):
        if w in flat and not (w == "离" and re.search(r"距离|离不开|形影不离|不离不弃", flat)) and not (w == "断" and "不断" in flat):
            out.append(("提醒", f"{occ}祝福里有「{w}」", "有人忌讳，换个说法"))
            break
    if occ == "生日" and p["age"] and p["age"] >= 60 and "寿" not in flat:
        out.append(("提醒", f"{p['name']} {p['age']} 岁，可以用「寿」", "如「福如东海，寿比南山」「健康长寿」"))
    if p["age"]:
        for m in re.finditer(r"(\d{1,3}|[一二三四五六七八九十百]+)\s*(岁|大寿|周岁)", flat):
            n = cn_num(m[1])
            if n and abs(n - p["age"]) > 1:
                out.append(("✘", f"写的是「{m[0]}」，名单上是 {p['age']} 岁", "核对一下年龄（虚岁、周岁差一岁可以）"))
                break
    # 语气
    if ELDER.search(p["rel"] + p["name"] + p["to"]):
        close = re.fullmatch(r"(爸|妈|爸爸|妈妈|父母|爸妈|老爸|老妈|[爸妈][、和]?[爸妈])", p["rel"] or p["to"] or p["name"])
        if "你" in flat and "您" not in flat and not close:
            out.append(("提醒", "对长辈、老师、领导用了「你」", "改成「您」"))
        sl = [w for w in SLANG if w in t]
        if sl:
            out.append(("提醒", f"对{p['rel'] or '长辈'}用了「{sl[0]}」这种网络用语", "正式一点"))
        if len(EMOJI.findall(t)) > 4 or flat.count("！") > 5:
            out.append(("提醒", "表情和感叹号太多", "对长辈、领导少用"))
    # 字数
    way = b.head.get("发送", "微信")
    lim = next((v for k, v in LIMIT.items() if k in way), 300)
    n = len(flat)
    if n > lim:
        out.append(("提醒", f"{n} 字，{way}偏长" + ("（短信 70 字一条，会拆成几条）" if "短信" in way else ""), f"压到 {lim} 字以内"))
    elif n < 8 and occ not in ("吊唁",):
        out.append(("提醒", f"只有 {n} 个字", "加一两句只对这个人说的话"))
    # 群发
    for o in others:
        s = similar(flat, re.sub(r"\s", "", o["text"]))
        if s >= 0.7:
            out.append(("提醒", f"和给「{o['name']}」的有 {s:.0%} 一样", "两个人认识的话会看出来是群发，换几句只对 TA 说的话"))
            break
    return [x if len(x) == 3 else x + ("",) for x in out]


def cn_num(s):
    if s.isdigit():
        return int(s)
    d = dict(zip("一二三四五六七八九", range(1, 10)))
    if s == "十":
        return 10
    if "百" in s:
        return 100
    if "十" in s:
        a, _, c = s.partition("十")
        return d.get(a, 1) * 10 + d.get(c, 0)
    return d.get(s)


def similar(a, b, n=6):
    def grams(t):
        t = "".join(re.findall(r"[一-鿿]", t))
        return {t[i:i + n] for i in range(max(len(t) - n + 1, 0))}
    ga, gb = grams(a), grams(b)
    if not ga or not gb:
        return 0.0
    return len(ga & gb) / min(len(ga), len(gb))


def parse_day(s):
    m = re.fullmatch(r"\s*(\d{4})\s*[年.\-/]\s*(\d{1,2})\s*[月.\-/]\s*(\d{1,2})\s*日?\s*", s or "")
    if not m:
        raise hk.UserError(f"日期写成 2027-02-06：{s}")
    return dt.date(int(m[1]), int(m[2]), int(m[3]))
