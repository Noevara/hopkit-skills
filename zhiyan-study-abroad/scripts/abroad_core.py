"""留学申请的计算和核对：选校表、语言和 GPA 对比、总花费折人民币、截止时间换北京时间、倒排日程、日历。

数字和日期都在这里算；AI 只写文字。不内置任何学校的信息，全部来自本人填的选校表。除读写 xlsx 用 openpyxl、
Windows 上时区数据用 tzdata 外只用标准库。
"""
from __future__ import annotations

import csv
import datetime as dt
import hashlib
import io
import re
from dataclasses import dataclass, field
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path

try:
    from zoneinfo import ZoneInfo, ZoneInfoNotFoundError
except ImportError:  # pragma: no cover
    raise SystemExit("Python 版本太老（要 3.9 以上）：用 <运行> 执行本技能的脚本")

APP_DIR = "留学申请"
APP_MD = "申请人.md"
TABLE_NAMES = ("选校表.xlsx", "选校表.csv")
WEEK = "一二三四五六日"
BJ_NAME = "Asia/Shanghai"


class UserError(Exception):
    pass


def tz(name: str):
    try:
        return ZoneInfo(name)
    except (ZoneInfoNotFoundError, ValueError):
        raise UserError(f"时区数据缺「{name}」：Windows 上要装 tzdata，用 <运行> 跑一次会自动装好") from None


# ---------------------------------------------------------------- 表头

HEADERS = ("学校", "项目", "国家或地区", "城市或时区", "学位", "轮次", "截止日期", "截止时间",
           "币种", "申请费", "每年学费", "全程学费", "每年生活费", "学制（月）",
           "语言考试", "语言总分", "语言小分", "GPA要求", "GPA满分", "推荐信（封）", "要交的材料",
           "官网链接", "查询日期", "本人核对过", "档位", "备注")
REQUIRED = ("学校", "项目", "截止日期")
ALIASES = {
    "学校名": "学校", "大学": "学校", "院校": "学校", "专业": "项目", "项目名": "项目", "program": "项目",
    "国家": "国家或地区", "地区": "国家或地区", "国家/地区": "国家或地区", "城市": "城市或时区", "时区": "城市或时区",
    "时区或城市": "城市或时区", "截止": "截止日期", "deadline": "截止日期", "截止日": "截止日期", "几点截止": "截止时间",
    "货币": "币种", "学费": "每年学费", "学费（每年）": "每年学费", "总学费": "全程学费", "学费（全程）": "全程学费",
    "生活费": "每年生活费", "生活费（每年）": "每年生活费", "学制": "学制（月）", "学制(月)": "学制（月）",
    "语言": "语言考试", "语言要求": "语言总分", "小分": "语言小分", "单项": "语言小分", "gpa": "GPA要求",
    "推荐信": "推荐信（封）", "推荐信(封)": "推荐信（封）", "推荐信数量": "推荐信（封）", "材料": "要交的材料",
    "链接": "官网链接", "官网": "官网链接", "网址": "官网链接", "查询时间": "查询日期", "核对过": "本人核对过",
    "已核对": "本人核对过", "梯度": "档位", "分档": "档位",
}


def _norm_head(h: str) -> str:
    h = re.sub(r"\s+", "", h or "").replace("(", "（").replace(")", "）")
    if h in HEADERS:
        return h
    return ALIASES.get(h, ALIASES.get(h.lower(), ALIASES.get(h.replace("（", "(").replace("）", ")"), h)))


def _cell(v) -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, int):
        return str(v)
    if isinstance(v, float):
        return f"{v:.4f}".rstrip("0").rstrip(".")
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%d") if (v.hour, v.minute) == (0, 0) else v.strftime("%Y-%m-%d %H:%M")
    if isinstance(v, dt.date):
        return v.isoformat()
    if isinstance(v, dt.time):
        return v.strftime("%H:%M")
    return str(v).strip()


def _rows(path: Path) -> list[tuple[int, list[str]]]:
    ext = path.suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        try:
            from openpyxl import load_workbook
        except ImportError:
            raise UserError("缺 openpyxl：用 <运行> 跑一次会自动装好 requirements.txt 里的包") from None
        try:
            wb = load_workbook(path, data_only=True, read_only=True)
        except Exception as e:  # noqa: BLE001
            raise UserError(f"{path.name} 打不开（{type(e).__name__}）：是不是正在 Excel 里编辑，或者不是 xlsx 文件") from None
        ws = wb["选校表"] if "选校表" in wb.sheetnames else wb.worksheets[0]
        out = [(i, [_cell(c) for c in r]) for i, r in enumerate(ws.iter_rows(values_only=True), 1)]
        wb.close()
        return out
    if ext in (".csv", ".txt"):
        raw = path.read_bytes()
        for enc in ("utf-8-sig", "gb18030"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            raise UserError(f"{path.name} 的编码认不出来：用 Excel 另存为「CSV UTF-8」")
        delim = "\t" if text.count("\t") > text.count(",") else ","
        return [(i, [c.strip() for c in r]) for i, r in enumerate(csv.reader(io.StringIO(text), delimiter=delim), 1)]
    if ext == ".xls":
        raise UserError(f"{path.name} 是老的 xls 格式：用 Excel 另存为 xlsx 再用")
    raise UserError(f"选校表要是 xlsx 或 csv（现在是 {path.suffix or '没有扩展名'}）")


# ---------------------------------------------------------------- 找文件夹

def resolve(arg: str | None) -> tuple[Path, Path | None]:
    """返回 (申请文件夹, 选校表路径或 None)。arg 可以是选校表、申请文件夹，或 留学申请/ 下的名称。"""
    if arg:
        p = Path(arg).expanduser()
        if p.is_file():
            return p.resolve().parent, p.resolve()
        if not p.is_dir() and (Path.cwd() / APP_DIR / arg).is_dir():
            p = Path.cwd() / APP_DIR / arg
        if not p.is_dir():
            raise UserError(f"找不到「{arg}」：写选校表的路径或申请文件夹（先运行 new 名称）")
        folder = p.resolve()
    else:
        here = Path.cwd()
        if (here / APP_MD).is_file() or any((here / n).is_file() for n in TABLE_NAMES):
            folder = here
        else:
            base = here / APP_DIR
            subs = sorted(d for d in base.glob("*") if d.is_dir()) if base.is_dir() else []
            if len(subs) != 1:
                raise UserError("没说是哪份申请：写申请文件夹（如 留学申请/小林）" + (f"；现有：{'、'.join(s.name for s in subs)}" if subs else "；还没有就先运行 new 名称"))
            folder = subs[0].resolve()
    have = [folder / n for n in TABLE_NAMES if (folder / n).is_file()]
    if len(have) > 1:
        raise UserError(f"{folder.name} 里同时有 选校表.xlsx 和 选校表.csv，不知道用哪个：留一个，另一个改名（如 选校表-旧.csv）")
    return folder, (have[0] if have else None)


# ---------------------------------------------------------------- 数字

def D(s) -> Decimal | None:
    s = str(s or "").strip().replace(",", "").replace("，", "")
    if not s:
        return None
    try:
        return Decimal(s)
    except InvalidOperation:
        return None


def fmt(x: Decimal | None, nd: int = 2) -> str:
    if x is None:
        return ""
    q = x.quantize(Decimal(1) / (Decimal(10) ** nd), ROUND_HALF_UP)
    s = f"{q:,.{nd}f}"
    return s.rstrip("0").rstrip(".") if "." in s else s


def yuan(x: Decimal | None) -> str:
    return "" if x is None else f"{x.quantize(Decimal(1), ROUND_HALF_UP):,}"


CURRENCY = {
    "USD": ("美元", "美金", "usd", "us$", "$"), "GBP": ("英镑", "gbp", "£"), "HKD": ("港币", "港元", "hkd", "hk$"),
    "AUD": ("澳元", "澳币", "aud", "a$"), "CAD": ("加元", "加币", "cad", "c$"), "EUR": ("欧元", "eur", "€"),
    "SGD": ("新加坡元", "新币", "坡币", "sgd", "s$"), "JPY": ("日元", "jpy", "円"), "NZD": ("新西兰元", "纽币", "nzd", "nz$"),
    "MOP": ("澳门元", "澳门币", "mop"), "KRW": ("韩元", "krw"), "CHF": ("瑞士法郎", "chf"), "SEK": ("瑞典克朗", "sek"),
    "DKK": ("丹麦克朗", "dkk"), "NOK": ("挪威克朗", "nok"), "MYR": ("马来西亚林吉特", "林吉特", "myr"),
    "CNY": ("人民币", "元", "rmb", "cny", "¥", "￥"),
}
_CUR_INDEX = sorted(((a, k) for k, v in CURRENCY.items() for a in (k.lower(), *v)), key=lambda x: -len(x[0]))


def currency_of(s: str) -> str | None:
    s = (s or "").strip().lower()
    if not s:
        return None
    if s.upper() in CURRENCY:
        return s.upper()
    for a, k in _CUR_INDEX:
        if a in s:
            return k
    return None


def money(s: str) -> tuple[Decimal | None, str | None, bool]:
    """「$120」「120 美元」「1.2万」-> (金额, 写在格子里的币种, 认得出)。空格子 -> (None, None, True)。"""
    s = (s or "").strip()
    if not s:
        return None, None, True
    cur = None
    m = re.search(r"\d[\d,，]*(?:\.\d+)?", s)
    if not m:
        return None, None, False
    rest = (s[:m.start()] + s[m.end():]).strip()
    mult = Decimal(1)
    if rest.startswith("万") or rest.endswith("万") or re.match(r"^万", s[m.end():].strip()):
        mult = Decimal(10000)
        rest = rest.replace("万", "", 1).strip()
    if rest.lower().rstrip("/年每年年 ") in ("k",):
        mult, rest = Decimal(1000), ""
    rest = re.sub(r"[/每]?\s*(?:年|学年|year|yr)$", "", rest, flags=re.I).strip()
    if rest:
        cur = currency_of(rest)
        if not cur:
            return None, None, False
    v = D(m.group())
    return (v * mult if v is not None else None), cur, v is not None


def months_of(s: str) -> Decimal | None:
    s = (s or "").strip()
    if not s:
        return None
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*(年|个月|月|months?|years?|yrs?|y|m)?", s, flags=re.I)
    if not m:
        return None
    v = Decimal(m[1])
    unit = (m[2] or "月").lower()
    return v * 12 if unit in ("年", "year", "years", "yr", "yrs", "y") else v


def parse_date(s: str) -> dt.date | None:
    s = (s or "").strip()
    m = re.search(r"((?:19|20)\d{2})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})", s)
    if not m:
        return None
    try:
        return dt.date(int(m[1]), int(m[2]), int(m[3]))
    except ValueError:
        return None


def parse_time(s: str) -> tuple[dt.time | None, str]:
    """「23:59」「11:59 PM ET」「5pm」「中午12点」-> (时间, 剩下的文字)。认不出时间 -> (None, 原文)。"""
    s = (s or "").strip()
    if not s:
        return None, ""
    t = s.replace("：", ":")
    m = re.search(r"(上午|中午|下午|晚上|凌晨)?\s*(\d{1,2})(?:\s*[:点时]\s*(\d{2}))?\s*(?:分)?\s*(am|pm|a\.m\.|p\.m\.)?", t, flags=re.I)
    if not m or (m[3] is None and not m[4] and not m[1] and "点" not in t and "时" not in t):
        if re.search(r"noon|中午", t, re.I) and not re.search(r"\d", t):
            return dt.time(12, 0), re.sub(r"noon|中午", "", t, flags=re.I).strip()
        if re.search(r"midnight|午夜", t, re.I) and not re.search(r"\d", t):
            return dt.time(23, 59), re.sub(r"midnight|午夜", "", t, flags=re.I).strip()
        return None, s
    h, mi = int(m[2]), int(m[3] or 0)
    ap = (m[4] or "").lower().replace(".", "")
    if ap == "pm" and h < 12 or m[1] in ("下午", "晚上") and h < 12:
        h += 12
    if ap == "am" and h == 12 or m[1] == "凌晨" and h == 12:
        h = 0
    if m[1] == "中午" and h < 11:
        h += 12
    if h == 24 and mi == 0:
        h, mi = 23, 59
    if not (0 <= h <= 23 and 0 <= mi <= 59):
        return None, s
    return dt.time(h, mi), (t[:m.start()] + t[m.end():]).strip(" ,，;；")


# ---------------------------------------------------------------- 时区

MULTI_TZ = {"美国": "美国", "usa": "美国", "us": "美国", "united states": "美国", "加拿大": "加拿大", "canada": "加拿大",
            "澳大利亚": "澳大利亚", "澳洲": "澳大利亚", "australia": "澳大利亚", "俄罗斯": "俄罗斯", "巴西": "巴西", "墨西哥": "墨西哥"}
COUNTRY_TZ = {
    "英国": "Europe/London", "uk": "Europe/London", "united kingdom": "Europe/London", "爱尔兰": "Europe/Dublin",
    "香港": "Asia/Hong_Kong", "中国香港": "Asia/Hong_Kong", "hong kong": "Asia/Hong_Kong", "澳门": "Asia/Macau",
    "中国澳门": "Asia/Macau", "台湾": "Asia/Taipei", "中国台湾": "Asia/Taipei", "中国": BJ_NAME, "中国大陆": BJ_NAME,
    "新加坡": "Asia/Singapore", "singapore": "Asia/Singapore", "日本": "Asia/Tokyo", "japan": "Asia/Tokyo",
    "韩国": "Asia/Seoul", "马来西亚": "Asia/Kuala_Lumpur", "泰国": "Asia/Bangkok", "德国": "Europe/Berlin",
    "法国": "Europe/Paris", "荷兰": "Europe/Amsterdam", "瑞士": "Europe/Zurich", "瑞典": "Europe/Stockholm",
    "丹麦": "Europe/Copenhagen", "芬兰": "Europe/Helsinki", "挪威": "Europe/Oslo", "意大利": "Europe/Rome",
    "西班牙": "Europe/Madrid", "比利时": "Europe/Brussels", "奥地利": "Europe/Vienna", "新西兰": "Pacific/Auckland",
    "葡萄牙": "Europe/Lisbon", "波兰": "Europe/Warsaw", "捷克": "Europe/Prague", "匈牙利": "Europe/Budapest",
}
_E, _C, _M, _P = "America/New_York", "America/Chicago", "America/Denver", "America/Los_Angeles"
CITY_TZ = {
    # 美国
    "纽约": _E, "new york": _E, "nyc": _E, "波士顿": _E, "boston": _E, "剑桥（美国）": _E, "费城": _E, "philadelphia": _E,
    "匹兹堡": _E, "pittsburgh": _E, "华盛顿特区": _E, "华盛顿dc": _E, "washington dc": _E, "dc": _E, "巴尔的摩": _E,
    "baltimore": _E, "普林斯顿": _E, "princeton": _E, "纽黑文": _E, "new haven": _E, "伊萨卡": _E, "ithaca": _E,
    "罗切斯特": _E, "rochester": _E, "安娜堡": "America/Detroit", "ann arbor": "America/Detroit", "底特律": "America/Detroit",
    "亚特兰大": _E, "atlanta": _E, "迈阿密": _E, "miami": _E, "达勒姆": _E, "durham": _E, "教堂山": _E, "chapel hill": _E,
    "罗利": _E, "夏洛茨维尔": _E, "雪城": _E, "syracuse": _E, "普罗维登斯": _E, "providence": _E, "哥伦布": _E,
    "columbus": _E, "西拉法叶": "America/Indiana/Indianapolis", "west lafayette": "America/Indiana/Indianapolis",
    "布卢明顿": "America/Indiana/Indianapolis", "印第安纳波利斯": "America/Indiana/Indianapolis",
    "芝加哥": _C, "chicago": _C, "埃文斯顿": _C, "evanston": _C, "休斯顿": _C, "houston": _C, "奥斯汀": _C, "austin": _C,
    "达拉斯": _C, "dallas": _C, "圣路易斯": _C, "st. louis": _C, "st louis": _C, "麦迪逊": _C, "madison": _C,
    "明尼阿波利斯": _C, "minneapolis": _C, "香槟": _C, "champaign": _C, "urbana": _C, "厄巴纳": _C, "纳什维尔": _C,
    "nashville": _C, "新奥尔良": _C, "大学城": _C, "college station": _C,
    "丹佛": _M, "denver": _M, "博尔德": _M, "boulder": _M, "盐湖城": _M, "salt lake city": _M,
    "凤凰城": "America/Phoenix", "phoenix": "America/Phoenix", "坦佩": "America/Phoenix", "tempe": "America/Phoenix",
    "图森": "America/Phoenix", "tucson": "America/Phoenix",
    "洛杉矶": _P, "los angeles": _P, "la": _P, "旧金山": _P, "san francisco": _P, "sf": _P, "伯克利": _P, "berkeley": _P,
    "斯坦福": _P, "stanford": _P, "帕洛阿尔托": _P, "palo alto": _P, "西雅图": _P, "seattle": _P, "圣地亚哥": _P,
    "san diego": _P, "尔湾": _P, "irvine": _P, "戴维斯": _P, "davis": _P, "圣塔芭芭拉": _P, "santa barbara": _P,
    "圣克鲁兹": _P, "santa cruz": _P, "帕萨迪纳": _P, "pasadena": _P, "波特兰": _P, "portland": _P, "圣何塞": _P,
    "san jose": _P, "檀香山": "Pacific/Honolulu", "honolulu": "Pacific/Honolulu",
    # 加拿大
    "多伦多": "America/Toronto", "toronto": "America/Toronto", "蒙特利尔": "America/Toronto", "montreal": "America/Toronto",
    "渥太华": "America/Toronto", "ottawa": "America/Toronto", "滑铁卢": "America/Toronto", "waterloo": "America/Toronto",
    "金斯顿": "America/Toronto", "kingston": "America/Toronto", "汉密尔顿": "America/Toronto", "hamilton": "America/Toronto",
    "伦敦（加拿大）": "America/Toronto", "魁北克城": "America/Toronto",
    "温哥华": "America/Vancouver", "vancouver": "America/Vancouver", "维多利亚": "America/Vancouver", "victoria": "America/Vancouver",
    "卡尔加里": "America/Edmonton", "calgary": "America/Edmonton", "埃德蒙顿": "America/Edmonton", "edmonton": "America/Edmonton",
    "温尼伯": "America/Winnipeg", "winnipeg": "America/Winnipeg", "萨斯卡通": "America/Regina", "saskatoon": "America/Regina",
    "哈利法克斯": "America/Halifax", "halifax": "America/Halifax",
    # 澳大利亚
    "悉尼": "Australia/Sydney", "sydney": "Australia/Sydney", "堪培拉": "Australia/Sydney", "canberra": "Australia/Sydney",
    "墨尔本": "Australia/Melbourne", "melbourne": "Australia/Melbourne", "布里斯班": "Australia/Brisbane",
    "brisbane": "Australia/Brisbane", "阿德莱德": "Australia/Adelaide", "adelaide": "Australia/Adelaide",
    "珀斯": "Australia/Perth", "perth": "Australia/Perth", "霍巴特": "Australia/Hobart", "hobart": "Australia/Hobart",
    "黄金海岸": "Australia/Brisbane", "gold coast": "Australia/Brisbane",
    # 时区写法
    "美东": _E, "美国东部": _E, "东部时间": _E, "et": _E, "est": _E, "edt": _E, "eastern": _E, "eastern time": _E,
    "美中": _C, "美国中部": _C, "中部时间": _C, "ct": _C, "cst": _C, "cdt": _C, "central": _C, "central time": _C,
    "美山地": _M, "山地时间": _M, "mt": _M, "mst": _M, "mdt": _M, "mountain": _M, "mountain time": _M,
    "美西": _P, "美国西部": _P, "太平洋时间": _P, "pt": _P, "pst": _P, "pdt": _P, "pacific": _P, "pacific time": _P,
    "英国时间": "Europe/London", "伦敦时间": "Europe/London", "gmt": "Europe/London", "bst": "Europe/London",
    "伦敦": "Europe/London", "london": "Europe/London", "爱丁堡": "Europe/London", "edinburgh": "Europe/London",
    "曼彻斯特": "Europe/London", "manchester": "Europe/London", "牛津": "Europe/London", "oxford": "Europe/London",
    "剑桥": "Europe/London", "cambridge": "Europe/London", "香港时间": "Asia/Hong_Kong", "hkt": "Asia/Hong_Kong",
    "北京时间": BJ_NAME, "utc": "UTC", "协调世界时": "UTC",
    "aest": "Australia/Sydney", "aedt": "Australia/Sydney", "awst": "Australia/Perth", "sgt": "Asia/Singapore",
    "cet": "Europe/Berlin", "cest": "Europe/Berlin", "jst": "Asia/Tokyo",
}
AOE = ("aoe", "anywhere on earth", "地球上任何地方")


@dataclass
class Zone:
    tzinfo: object
    label: str


def zone_of(country: str, city: str, extra: str = "") -> tuple[Zone | None, str, str]:
    """返回 (时区, 出错就是 ✗ 的原因, ⚠ 提醒)。"""
    c = (country or "").strip()
    raw = (city or "").strip() or (extra or "").strip()
    key = re.sub(r"\s+", " ", raw.lower()).strip(" .,，;；")
    if key:
        if key in AOE:
            return Zone(dt.timezone(dt.timedelta(hours=-12)), "AoE（UTC-12）"), "", ""
        m = re.fullmatch(r"(?:utc|gmt)\s*([+-])\s*(\d{1,2})(?::?(\d{2}))?", key)
        if m:
            off = dt.timedelta(hours=int(m[2]), minutes=int(m[3] or 0)) * (1 if m[1] == "+" else -1)
            return Zone(dt.timezone(off), raw.upper().replace(" ", "")), "", ""
        if "/" in raw and re.fullmatch(r"[A-Za-z_]+/[A-Za-z_/\-]+", raw):
            try:
                return Zone(ZoneInfo(raw), raw), "", ""
            except (ZoneInfoNotFoundError, ValueError):
                return None, f"认不出时区「{raw}」：写城市（波士顿）、时区（美东）或 America/New_York 这样的写法", ""
        name = CITY_TZ.get(key) or CITY_TZ.get(re.sub(r"[市州]$", "", key))
        if name:
            return Zone(tz(name), raw), "", ""
    ckey = c.lower()
    if ckey in MULTI_TZ:
        if key:
            return None, f"认不出「{raw}」是哪个时区：{MULTI_TZ[ckey]}跨好几个时区，写学校所在城市（如 波士顿、芝加哥、洛杉矶）或时区（美东、美西）", ""
        return None, f"{MULTI_TZ[ckey]}跨好几个时区：在「城市或时区」写学校所在城市（如 波士顿）或官网写的时区（如 ET）", ""
    name = COUNTRY_TZ.get(ckey) or COUNTRY_TZ.get(ckey.replace("特别行政区", ""))
    if name:
        warn = f"「{raw}」没认出来，按{c}的时区算" if key else ""
        return Zone(tz(name), c), "", warn
    if not c and not key:
        return None, "不知道按哪个时区算：写「国家或地区」（美国、加拿大、澳大利亚还要写城市或时区）", ""
    return None, f"认不出「{c or raw}」的时区：写城市或时区（如 America/New_York、UTC+1）", ""


# ---------------------------------------------------------------- 语言和 GPA

TESTS = {
    "雅思": ("雅思", "ielts", "雅思学术", "ielts academic", "ukvi雅思"), "托福": ("托福", "toefl", "toefl ibt", "托福ibt", "ibt"),
    "PTE": ("pte", "pte学术", "pte academic"), "多邻国": ("多邻国", "duolingo", "det", "duolingo english test"),
}
_TEST_INDEX = sorted(((a, k) for k, v in TESTS.items() for a in (k.lower(), *v)), key=lambda x: -len(x[0]))
SUBS = {"听": ("听", "听力", "l", "listening"), "读": ("读", "阅读", "r", "reading"),
        "说": ("说", "口语", "s", "speaking"), "写": ("写", "写作", "w", "writing")}
_SUB_INDEX = {a: k for k, v in SUBS.items() for a in v}
SUB_ORDER = "听读说写"


def test_of(s: str) -> str | None:
    k = re.sub(r"\s+", " ", (s or "").strip().lower())
    if not k:
        return None
    for a, name in _TEST_INDEX:
        if k == a or k.startswith(a):
            return name
    return None


def parse_subs(s: str) -> tuple[dict, Decimal | None, bool]:
    """「听7.5 读7 写6 说6.5」-> ({听:7.5…}, None, True)；「6.5」「单项6」「每项 22」-> ({}, 6.5, True)。"""
    s = (s or "").strip()
    if not s:
        return {}, None, True
    out = {}
    for m in re.finditer(r"([A-Za-z一-鿿]+)\s*[:：]?\s*(\d+(?:\.\d+)?)", s):
        lab = m[1].lower()
        lab = re.sub(r"^(?:单项|每项|小分|各项|单科)", "", lab)
        if lab in _SUB_INDEX:
            out[_SUB_INDEX[lab]] = Decimal(m[2])
        elif lab in ("", "不低于", "均", "都", "最低", "min", "each", "不低于each"):
            pass
        else:
            return {}, None, False
    if out:
        return out, None, True
    m = re.search(r"\d+(?:\.\d+)?", s)
    return ({}, Decimal(m.group()), True) if m else ({}, None, False)


@dataclass
class Score:
    test: str
    total: Decimal | None
    subs: dict
    date: dt.date | None


APP_KEYS = ("本科学校和专业", "GPA", "预算（人民币）", "申请方向", "其他考试")
APP_TEMPLATE = """# 申请人

<!-- 只写真实的信息。尖括号里的说明可以删掉；没有的项整行删掉。 -->

- 本科学校和专业：【待填写】
- GPA：【待填写，如 3.62 / 4.0 或 86.5 / 100】
- 雅思：【有就写，如 总分 7.0；听 7.5 读 7 说 6.5 写 6；考试日期 2026-08-20】
- 托福：【有就写，如 总分 102；阅读 27 听力 26 口语 23 写作 26；考试日期 2026-09-12】
- 其他考试：【GRE、GMAT 等，有就写】
- 预算（人民币）：【全部读完大约能花多少，如 80 万】
- 申请方向：【待填写】

## 经历要点

<!-- 写文书只用这里和你给的材料里有的事。每条写清：什么时候、在哪、做了什么、结果（有数字写数字）。 -->

- 【待填写】
"""


def strip_comments(s: str) -> str:
    return re.sub(r"<!--.*?-->", "", s, flags=re.S)


def parse_app(md: str) -> tuple[dict, dict]:
    """申请人.md -> (字段, {考试: Score})。"""
    fields, scores = {}, {}
    for ln in strip_comments(md).splitlines():
        m = re.match(r"\s*[-*]\s*([^：:]{1,12})[：:]\s*(.*)$", ln)
        if not m:
            continue
        k, v = m[1].strip(), m[2].strip()
        if re.search(r"【待填写|【有就写", v):
            v = ""
        t = test_of(k)
        if t:
            if v:
                total = re.search(r"总分\s*[:：]?\s*(\d+(?:\.\d+)?)", v)
                date = parse_date(v)
                body = re.sub(r"总分\s*[:：]?\s*\d+(?:\.\d+)?|(?:考试日期|日期|考于)\s*[:：]?\s*\S+|(?:19|20)\d{2}\s*[-/.年]\s*\d{1,2}\s*[-/.月]\s*\d{1,2}\s*日?", " ", v)
                body = re.sub(r"[；;，,、]", " ", body)
                subs, one, _ok = parse_subs(body)
                tv = Decimal(total[1]) if total else (one if not subs else None)
                scores[t] = Score(t, tv, subs, date)
            continue
        fields[k] = v
    return fields, scores


def parse_gpa(s: str) -> tuple[Decimal | None, Decimal | None]:
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:/|／|满分|（满分|\(满分|out of)\s*(\d+(?:\.\d+)?)", s or "")
    if m:
        return Decimal(m[1]), Decimal(m[2])
    v = re.search(r"\d+(?:\.\d+)?", s or "")
    return (Decimal(v.group()), None) if v else (None, None)


def budget_of(s: str) -> Decimal | None:
    v, cur, ok = money(s)
    if v is None or not ok or cur not in (None, "CNY"):
        return None
    return v


# ---------------------------------------------------------------- 选校表

TIERS = {"冲刺": ("冲刺", "梦校", "reach", "dream", "冲"), "匹配": ("匹配", "主申", "match", "核心", "稳"),
         "保底": ("保底", "safety", "safe", "保")}


def tier_of(s: str) -> str:
    k = (s or "").strip().lower()
    for name, al in TIERS.items():
        if k in al:
            return name
    return (s or "").strip()


@dataclass
class School:
    row: int
    d: dict
    zone: Zone | None = None
    local: dt.datetime | None = None
    bj: dt.datetime | None = None
    time_given: bool = True
    cur: str | None = None
    fee: Decimal | None = None
    total: Decimal | None = None
    total_cny: Decimal | None = None
    cost_note: str = ""
    lang: str = ""
    lang_ok: bool | None = None
    gpa: str = ""
    letters: int = 0
    bad: list = field(default_factory=list)
    ask: list = field(default_factory=list)
    warn: list = field(default_factory=list)

    @property
    def name(self) -> str:
        r = self.d.get("轮次", "")
        return f"{self.d.get('学校', '')} {self.d.get('项目', '')}" + (f"（{r}）" if r else "")


@dataclass
class Table:
    path: Path
    schools: list
    bad: list = field(default_factory=list)      # (行, 说明)
    warn: list = field(default_factory=list)
    ask: list = field(default_factory=list)
    ignored: list = field(default_factory=list)
    rates: dict = field(default_factory=dict)
    rate_date: str = ""
    tiers: dict = field(default_factory=dict)


def read_table(path: Path) -> tuple[list[str], list[tuple[int, dict]], list[str]]:
    rows = _rows(path)
    head_i, heads = None, []
    for i, cells in rows[:10]:
        names = [_norm_head(c) for c in cells]
        if sum(n in HEADERS for n in names) >= 3 and "学校" in names:
            head_i, heads = i, names
            break
    if head_i is None:
        raise UserError(f"{path.name} 前 10 行里没找到表头：第一行要有 学校、项目、截止日期 这几列（照 new 建的模板填最省事）")
    miss = [h for h in REQUIRED if h not in heads]
    if miss:
        raise UserError(f"{path.name} 缺这几列：{'、'.join(miss)}")
    ignored = [h for h in heads if h and h not in HEADERS]
    out = []
    for i, cells in rows:
        if i <= head_i or not any(c.strip() for c in cells):
            continue
        d = {h: (cells[j].strip() if j < len(cells) else "") for j, h in enumerate(heads) if h in HEADERS}
        out.append((i, d))
    return heads, out, ignored


def _lang(s: School, scores: dict, deadline: dt.date | None) -> None:
    need_test = test_of(s.d.get("语言考试", ""))
    need_total = D(re.sub(r"[^\d.]", "", s.d.get("语言总分", "")) or None)
    subs_need, one_need, ok = parse_subs(s.d.get("语言小分", ""))
    if s.d.get("语言考试") and not need_test:
        s.bad.append(f"语言考试「{s.d['语言考试']}」认不出：写 雅思、托福、PTE 或 多邻国")
        return
    if not ok:
        s.bad.append(f"语言小分「{s.d.get('语言小分')}」看不懂：写一个数字（每项都要这么多），或 听6.5 读6.5 说6 写6")
        return
    if not need_test:
        s.lang = "没填语言要求" if not (need_total or subs_need or one_need) else "填了分数但没写是哪种考试"
        if need_total or subs_need or one_need:
            s.bad.append("填了语言分数，要在「语言考试」写是雅思、托福、PTE 还是多邻国")
        return
    req = f"{need_test} 总分 {fmt(need_total)}" if need_total else need_test
    if one_need is not None:
        req += f"，每项 {fmt(one_need)}"
    elif subs_need:
        req += "，" + " ".join(f"{k}{fmt(subs_need[k])}" for k in SUB_ORDER if k in subs_need)
    mine = scores.get(need_test)
    if not mine:
        have = "、".join(scores) or "还没填任何语言成绩"
        s.lang = f"要 {req}；你没有{need_test}成绩（{have}）"
        s.lang_ok = None
        if scores:
            s.warn.append(f"学校写的是{need_test}，你有的是{have}：不同考试的分数脚本不换算，要么考{need_test}，要么到官网看认不认你考的那种")
        return
    gaps = []
    if need_total is not None:
        if mine.total is None:
            gaps.append("申请人.md 里没写总分")
        elif mine.total < need_total:
            gaps.append(f"总分 {fmt(mine.total)} 差 {fmt(need_total - mine.total)}")
    want = {k: one_need for k in SUB_ORDER} if one_need is not None else subs_need
    unknown = []
    for k in SUB_ORDER:
        if k not in want:
            continue
        if k not in mine.subs:
            unknown.append(k)
        elif mine.subs[k] < want[k]:
            gaps.append(f"{k} {fmt(mine.subs[k])} 差 {fmt(want[k] - mine.subs[k])}")
    if gaps:
        s.lang, s.lang_ok = f"要 {req}；不够：" + "；".join(gaps), False
    elif unknown:
        s.lang, s.lang_ok = f"要 {req}；总分够，{'、'.join(unknown)}的小分你没填，比不了", None
    else:
        s.lang, s.lang_ok = f"要 {req}；够", True
    if mine.date and deadline:
        try:
            exp = mine.date.replace(year=mine.date.year + 2)
        except ValueError:
            exp = mine.date.replace(year=mine.date.year + 2, day=28)
        if exp < deadline:
            s.warn.append(f"{need_test}成绩是 {mine.date} 考的，截止前（{exp}）就满 2 年了：多数学校只认 2 年内的成绩，以学校要求为准")


def _gpa(s: School, mine: tuple) -> None:
    need, scale = parse_gpa(s.d.get("GPA要求", ""))
    if s.d.get("GPA满分"):
        scale = D(re.sub(r"[^\d.]", "", s.d["GPA满分"])) or scale
    my, my_scale = mine
    if need is None:
        s.gpa = "没填 GPA 要求"
        return
    req = f"{fmt(need)}" + (f" / {fmt(scale)}" if scale else "")
    if my is None:
        s.gpa = f"要 {req}；申请人.md 里没写你的 GPA"
    elif not scale or not my_scale:
        s.gpa = f"要 {req}；你的是 {fmt(my)}{' / ' + fmt(my_scale) if my_scale else ''}，满分没写全，比不了"
    elif scale != my_scale:
        s.gpa = f"要 {req}；你的是 {fmt(my)} / {fmt(my_scale)}，满分不同，按学校要求的方法换算（脚本不换算）"
    elif my >= need:
        s.gpa = f"要 {req}；你 {fmt(my)}，够"
    else:
        s.gpa = f"要 {req}；你 {fmt(my)}，差 {fmt(need - my)}"


def _cost(s: School, rates: dict) -> None:
    cur = currency_of(s.d.get("币种", "")) if s.d.get("币种") else None
    if s.d.get("币种") and not cur:
        s.bad.append(f"币种「{s.d['币种']}」认不出：写 美元、英镑、港币、澳元、加元、欧元，或 USD 这样的代码")
        return
    vals, missing = {}, []
    for k in ("申请费", "每年学费", "全程学费", "每年生活费"):
        v, c, ok = money(s.d.get(k, ""))
        if not ok:
            s.bad.append(f"{k}「{s.d.get(k)}」看不懂：只写数字，币种写在「币种」那一列")
            return
        if c:
            if cur and c != cur:
                s.bad.append(f"{k}写的是 {c}，和这一行的币种 {cur} 不一样：一行里的钱用同一种币种")
                return
            cur = cur or c
        vals[k] = v
    months = months_of(s.d.get("学制（月）", ""))
    if s.d.get("学制（月）") and months is None:
        s.bad.append(f"学制「{s.d['学制（月）']}」看不懂：写月数，如 12、18、24")
        return
    s.cur, s.fee = cur, vals["申请费"]
    if any(v is not None for v in vals.values()) and not cur:
        s.bad.append("填了钱数但没写币种：在「币种」写 美元、英镑、港币……")
        return
    years = months / 12 if months else None
    if vals["全程学费"] is not None:
        tuition = vals["全程学费"]
    elif vals["每年学费"] is not None and years:
        tuition = vals["每年学费"] * years
    else:
        tuition = None
        missing.append("学费" if vals["每年学费"] is None else "学制")
    if vals["每年生活费"] is not None and years:
        living = vals["每年生活费"] * years
    else:
        living = None
        missing.append("每年生活费" if vals["每年生活费"] is None else "学制")
    if vals["申请费"] is None:
        missing.append("申请费")
    if missing:
        s.cost_note = "缺 " + "、".join(dict.fromkeys(missing)) + "，没算总花费"
        return
    s.total = tuition + living + vals["申请费"]
    rate = Decimal(1) if cur == "CNY" else rates.get(cur)
    if rate is None:
        s.cost_note = f"没给 {cur} 汇率，人民币那一列空着"
    else:
        s.total_cny = s.total * rate


def check_table(path: Path, app_md: str = "", today: dt.date | None = None, rates: dict | None = None,
                rate_date: str = "", now: dt.datetime | None = None) -> Table:
    today = today or dt.date.today()
    bj = tz(BJ_NAME)
    now = now or dt.datetime.combine(today, dt.time(0, 0), bj)
    rates = rates or {}
    fields, scores = parse_app(app_md)
    mine_gpa = parse_gpa(fields.get("GPA", ""))
    heads, rows, ignored = read_table(path)
    t = Table(path, [], ignored=ignored, rates=rates, rate_date=rate_date)
    if not rows:
        raise UserError(f"{path.name} 里还没有学校：一行填一个项目")
    seen = {}
    for i, d in rows:
        s = School(i, d)
        for k in REQUIRED:
            if not d.get(k):
                s.bad.append(f"缺「{k}」")
        key = (d.get("学校"), d.get("项目"), d.get("轮次"))
        if all(key[:2]) and key in seen:
            s.bad.append(f"和第 {seen[key]} 行是同一个项目、同一轮：删掉一行，或者在「轮次」写清第几轮")
        seen.setdefault(key, i)
        date = parse_date(d.get("截止日期", ""))
        if d.get("截止日期") and not date:
            if re.search(r"滚动|rolling", d["截止日期"], re.I):
                s.bad.append("滚动录取也要写一个日期：写你打算提交的日期（越早越好），「轮次」写「滚动录取」")
            else:
                s.bad.append(f"截止日期「{d['截止日期']}」看不懂：写成 2027-01-15")
        tm, rest = parse_time(d.get("截止时间", ""))
        if d.get("截止时间") and tm is None:
            s.bad.append(f"截止时间「{d['截止时间']}」看不懂：写成 23:59 或 5:00 PM")
        if tm is None:
            tm, s.time_given = dt.time(23, 59), False
        zone, why, warn = zone_of(d.get("国家或地区", ""), d.get("城市或时区", ""), rest)
        if why:
            s.bad.append(why)
        if warn:
            s.warn.append(warn)
        s.zone = zone
        if date and zone:
            s.local = dt.datetime.combine(date, tm, zone.tzinfo)
            s.bj = s.local.astimezone(bj)
            if s.bj <= now:
                s.bad.append(f"截止时间已经过了（北京时间 {s.bj:%Y-%m-%d %H:%M}）：确认是不是写错了年份，过了的项目从表里删掉")
            if not s.time_given:
                s.ask.append("没写几点截止，先按当地 23:59 算：请到官网核对截止的具体时间")
        _lang(s, scores, date)
        _gpa(s, mine_gpa)
        _cost(s, rates)
        n = d.get("推荐信（封）", "")
        if n:
            m = re.fullmatch(r"\s*(\d+)\s*封?\s*", n)
            if m:
                s.letters = int(m[1])
            else:
                s.bad.append(f"推荐信「{n}」看不懂：只写几封，如 3")
        link = d.get("官网链接", "")
        qd = parse_date(d.get("查询日期", ""))
        if not link:
            s.ask.append("没写官网链接")
        elif not re.match(r"https?://\S+\.\S+", link):
            s.ask.append(f"官网链接「{link[:30]}」看着不像网址")
        if not d.get("查询日期"):
            s.ask.append("没写查询日期")
        elif not qd:
            s.ask.append(f"查询日期「{d['查询日期']}」看不懂：写成 2026-11-09")
        elif qd > today:
            s.ask.append(f"查询日期 {qd} 比今天还晚，是不是写错了")
        elif (today - qd).days > 60:
            s.warn.append(f"官网是 {qd} 查的，过了 {(today - qd).days} 天：截止前再打开官网核对一次")
        if (d.get("本人核对过") or "").strip() not in ("是", "已核对", "核对过", "yes", "Yes", "YES", "y", "Y", "√", "✓"):
            s.ask.append("「本人核对过」还没填「是」：要你自己打开官网，把截止日期、语言要求和费用对一遍")
        t.schools.append(s)
    t.schools.sort(key=lambda s: (s.bj or dt.datetime.max.replace(tzinfo=bj), s.row))
    for s in t.schools:
        t.bad += [(s.row, s.name, x) for x in s.bad]
        t.ask += [(s.row, s.name, x) for x in s.ask]
        t.warn += [(s.row, s.name, x) for x in s.warn]
    tiers = {}
    for s in t.schools:
        tiers.setdefault(tier_of(s.d.get("档位", "")) or "未填", []).append(s)
    if t.schools and "保底" not in tiers and not (len(tiers) == 1 and "未填" in tiers):
        t.warn.append((0, "档位", "没有保底档：要不要加一两所把握大的项目，由你决定"))
    budget = budget_of(fields.get("预算（人民币）", ""))
    if budget:
        over = [s for s in t.schools if s.total_cny is not None and s.total_cny > budget]
        for s in over:
            t.warn.append((s.row, s.name, f"总花费约 {yuan(s.total_cny)} 元，超过预算 {yuan(budget)} 元 {yuan(s.total_cny - budget)} 元"))
    t.tiers = {k: len(tiers[k]) for k in (*TIERS, "未填") if k in tiers}
    return t


def parse_rates(items: list[str]) -> dict:
    out = {}
    for it in items or ():
        m = re.fullmatch(r"\s*([A-Za-z]{3}|[^\s=]+)\s*=\s*(\d+(?:\.\d+)?)\s*", it)
        cur = currency_of(m[1]) if m else None
        if not m or not cur:
            raise UserError(f"汇率「{it}」看不懂：写成 --rate USD=7.12（1 美元换多少人民币）")
        out[cur] = Decimal(m[2])
    return out


def _local_label(s: School) -> str:
    if not s.local:
        return s.d.get("截止日期", "")
    off = s.local.utcoffset()
    h = off.total_seconds() / 3600
    utc = f"UTC{'+' if h >= 0 else '-'}{abs(h):g}"
    return f"{s.local:%Y-%m-%d %H:%M}（{s.zone.label}，{utc}）" + ("" if s.time_given else " ?")


def bj_label(x: dt.datetime | None) -> str:
    return f"{x:%Y-%m-%d %H:%M} 周{WEEK[x.weekday()]}" if x else ""


COMPARE_HEAD = ("档位", "学校", "项目", "轮次", "截止（当地）", "截止（北京时间）", "还有几天", "语言", "GPA", "推荐信",
                "币种", "申请费", "总花费（当地币种）", "总花费（人民币）", "花费说明", "官网链接", "查询日期", "要本人确认")


def compare_rows(t: Table, today: dt.date) -> list[list]:
    out = []
    for s in t.schools:
        days = (s.bj.date() - today).days if s.bj else ""
        out.append([tier_of(s.d.get("档位", "")), s.d.get("学校", ""), s.d.get("项目", ""), s.d.get("轮次", ""),
                    _local_label(s), bj_label(s.bj), days, s.lang, s.gpa, s.letters or "",
                    s.cur or "", fmt(s.fee), fmt(s.total), yuan(s.total_cny), s.cost_note,
                    s.d.get("官网链接", ""), s.d.get("查询日期", ""), "；".join(s.ask)])
    return out


def compare_md(t: Table, today: dt.date) -> str:
    rows = compare_rows(t, today)
    L = ["# 选校比较", "",
         f"> 按截止时间排。截止时间已经换成北京时间（夏令时算进去了）；总花费 =（每年学费 + 每年生活费）× 学制 + 申请费，"
         f"填了全程学费的用全程学费。数字来自你填的选校表，以学校官网为准。", ""]
    used = {k: v for k, v in sorted(t.rates.items()) if any(s.cur == k for s in t.schools)}
    if used:
        L.append("> 汇率（你给的，" + (t.rate_date or "没写日期") + "）：" + "；".join(f"1 {k} = {fmt(v, 4)} 元" for k, v in used.items()))
        L.append("")
    L.append("档位（你自己定的）：" + "，".join(f"{k} {v} 所" for k, v in t.tiers.items()))
    L.append("")
    cols = (0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 13, 14)
    L.append("| " + " | ".join(COMPARE_HEAD[c] for c in cols) + " |")
    L.append("|" + "---|" * len(cols))
    for r in rows:
        cells = [str(r[c]).replace("|", "／") for c in cols]
        if r[13] == "" and r[12]:
            cells[10] = f"{r[12]} {r[10]}"
        L.append("| " + " | ".join(cells) + " |")
    if t.warn:
        L += ["", "**提醒：**", *[f"- {n}：{x}" if n != "档位" else f"- {x}" for _, n, x in t.warn]]
    if t.ask:
        L += ["", "**要本人确认：**", *[f"- {n}：{x}" for _, n, x in t.ask]]
    L += ["", "录取看的是整体材料，这张表只把你的成绩和学校写明的要求逐项对比，不预测能不能录。"]
    return "\n".join(L) + "\n"


def _xlsx(path: Path, sheets: list[tuple[str, tuple, list[list], tuple]]) -> None:
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
    except ImportError:
        raise UserError("缺 openpyxl：用 <运行> 跑一次会自动装好 requirements.txt 里的包") from None
    wb = Workbook()
    wb.remove(wb.active)
    for title, head, rows, widths in sheets:
        ws = wb.create_sheet(title)
        ws.append(list(head))
        for r in rows:
            ws.append(list(r))
        for j, w in enumerate(widths, 1):
            c = ws.cell(1, j)
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="2F5D50")
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.column_dimensions[c.column_letter].width = w
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(vertical="top", wrap_text=True)
        ws.freeze_panes = "A2"
    wb.properties.creator = ""
    wb.save(path)


def write_compare(t: Table, folder: Path, today: dt.date) -> tuple[Path, Path]:
    md = folder / "选校比较.md"
    md.write_text(compare_md(t, today), encoding="utf-8")
    xl = folder / "选校比较.xlsx"
    _xlsx(xl, [("选校比较", COMPARE_HEAD, compare_rows(t, today),
                (6, 18, 22, 10, 26, 20, 8, 34, 30, 7, 6, 8, 14, 14, 22, 30, 11, 40))])
    return md, xl


def write_table_template(path: Path) -> None:
    if path.suffix.lower() == ".csv":
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            csv.writer(f).writerow(HEADERS)
        return
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
    except ImportError:
        raise UserError("缺 openpyxl：用 <运行> 跑一次会自动装好 requirements.txt 里的包") from None
    wb = Workbook()
    ws = wb.active
    ws.title = "选校表"
    ws.append(list(HEADERS))
    widths = (16, 22, 10, 12, 8, 10, 12, 10, 8, 8, 10, 10, 10, 9, 9, 9, 18, 9, 8, 9, 26, 30, 11, 9, 8, 20)
    for j, (h, w) in enumerate(zip(HEADERS, widths), 1):
        c = ws.cell(1, j)
        c.font = Font(bold=True, color="FFFFFF" if h in REQUIRED else "333333")
        c.fill = PatternFill("solid", fgColor="2F5D50" if h in REQUIRED else "DCE8E3")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.column_dimensions[c.column_letter].width = w
    ws.freeze_panes = "C2"
    tip = wb.create_sheet("怎么填")
    for ln in (
        "一行填一个项目；同一个项目分几轮申请的，每轮一行，「轮次」写第几轮。深色表头的三列必填：学校、项目、截止日期。",
        "所有数字都从学校官网抄，抄完在「官网链接」贴网址、「查询日期」写哪天查的；自己打开官网核对过，「本人核对过」写「是」。",
        "截止日期写成 2027-01-15；截止时间写官网上的，如 23:59、5:00 PM，没写就空着（先按当地 23:59 算）。",
        "国家或地区：英国、香港、新加坡这类一个时区的写国家就行；美国、加拿大、澳大利亚要在「城市或时区」写城市（波士顿）或时区（美东、ET）。",
        "币种写一次（美元、英镑、港币……），申请费、学费、生活费只写数字。官网只给全程学费的填「全程学费」，给每年的填「每年学费」。",
        "学制写月数：一年制写 12，一年半写 18。",
        "语言考试写 雅思、托福、PTE 或 多邻国；学校认好几种的，填你考的那种的要求。语言小分写一个数字（每项都要这么多），或 听6.5 读6.5 说6 写6。",
        "GPA要求和GPA满分照官网写；满分和你的不一样时不比较，按学校要求的方法换算。",
        "要交的材料用顿号隔开，如 成绩单、在读证明、CV、SOP、作品集。",
        "档位（冲刺、匹配、保底）由你自己定，可以不填。",
        "滚动录取的项目，截止日期写你打算提交的日期，「轮次」写「滚动录取」。",
        "也可以用 CSV（另存为「CSV UTF-8」），表头一样。",
    ):
        tip.append([ln])
    tip.column_dimensions["A"].width = 110
    wb.save(path)


# ---------------------------------------------------------------- 倒排

DEFAULT_WEEKS = (("通知推荐人", 6, "把推荐人素材表和截止日期发给推荐人，确认他们来得及"),
                 ("文书定稿", 4, "PS / SOP 等文书改完，过一遍事实核对"),
                 ("开成绩单和在读证明", 3, "到教务处开中英文成绩单、在读证明，扫描件和原件各留一份"),
                 ("提交网申", 1, "交申请费、上传材料；留出一周余量，防止系统卡顿"))


@dataclass
class Step:
    date: dt.date
    school: School | None
    what: str
    note: str
    deadline: bool = False


def plan(t: Table, today: dt.date, weeks: dict | None = None) -> tuple[list[Step], list[str]]:
    weeks = weeks or {}
    steps, warns = [], []
    for s in t.schools:
        if not s.bj:
            continue
        dd = s.bj.date()
        note = f"北京时间 {s.bj:%H:%M} 截止，当地是 {s.local:%Y-%m-%d %H:%M}（{s.zone.label}）"
        if not s.time_given:
            note += "；官网没写几点，按当地 23:59 算，请到官网核对"
        steps.append(Step(dd, s, "截止", note, True))
        for what, w, note in DEFAULT_WEEKS:
            n = weeks.get(what, w)
            if n is None or n <= 0:
                continue
            day = dd - dt.timedelta(weeks=n)
            steps.append(Step(day, s, what, note))
            if day < today:
                warns.append(f"{s.name}：「{what}」应该在 {day} 前做（截止前 {n} 周），已经晚了 {(today - day).days} 天，尽快做")
        left = (dd - today).days
        if 0 <= left <= 7:
            warns.append(f"{s.name}：离截止只剩 {left} 天（北京时间 {s.bj:%m-%d %H:%M}）")
    by_week = {}
    for s in t.schools:
        if s.bj:
            y, w, _ = s.bj.date().isocalendar()
            by_week.setdefault((y, w), []).append(s)
    for (y, w), xs in sorted(by_week.items()):
        if len(xs) >= 3:
            mon = dt.date.fromisocalendar(y, w, 1)
            warns.append(f"{mon:%m-%d} 那一周有 {len(xs)} 所截止（{'、'.join(x.name for x in xs)}）：文书和网申尽量提前分开做")
    steps.sort(key=lambda x: (x.date, 0 if x.deadline else 1, x.school.bj if x.school else dt.datetime.max, x.what))
    return steps, warns


TIMELINE_HEAD = ("日期（北京时间）", "星期", "学校和项目", "事项", "说明")


def timeline_rows(steps: list[Step]) -> list[list]:
    out = [[f"{x.date:%Y-%m-%d}", f"周{WEEK[x.date.weekday()]}", x.school.name if x.school else "", x.what, x.note] for x in steps]
    out.append(["拿到录取后", "", "全部", "签证", "到目标国家或地区的使馆、签证官网查材料清单和预约时间（规则常变，以官网为准）"])
    return out


def _esc(s: str) -> str:
    return s.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def _fold(line: str) -> str:
    if len(line.encode("utf-8")) <= 75:
        return line
    out, cur, limit = [], b"", 75
    for ch in line:
        e = ch.encode("utf-8")
        if len(cur) + len(e) > limit:
            out.append(cur.decode("utf-8"))
            cur, limit = b"", 74
        cur += e
    out.append(cur.decode("utf-8"))
    return "\r\n ".join(out)


def write_ics(path: Path, steps: list[Step], today: dt.date) -> None:
    L = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//study-abroad//CN", "CALSCALE:GREGORIAN", "METHOD:PUBLISH",
         "X-WR-CALNAME:申请时间表"]
    stamp = today.strftime("%Y%m%dT000000Z")
    for x in steps:
        name = x.school.name if x.school else ""
        uid = hashlib.md5(f"{name}|{x.what}|{x.date}".encode()).hexdigest()[:16]
        L += ["BEGIN:VEVENT", f"UID:{uid}@study-abroad", f"DTSTAMP:{stamp}"]
        if x.deadline:
            u = x.school.bj.astimezone(dt.timezone.utc)
            L += [f"DTSTART:{u:%Y%m%dT%H%M%SZ}", f"DTEND:{u:%Y%m%dT%H%M%SZ}", f"SUMMARY:{_esc('截止：' + name)}",
                  f"DESCRIPTION:{_esc(x.note + '。以学校官网为准。')}",
                  "BEGIN:VALARM", "ACTION:DISPLAY", f"DESCRIPTION:{_esc('明天截止：' + name)}", "TRIGGER:-P1D", "END:VALARM"]
        else:
            L += [f"DTSTART;VALUE=DATE:{x.date:%Y%m%d}", f"DTEND;VALUE=DATE:{x.date + dt.timedelta(1):%Y%m%d}",
                  f"SUMMARY:{_esc(x.what + '：' + name)}", f"DESCRIPTION:{_esc(x.note)}"]
        L.append("END:VEVENT")
    L.append("END:VCALENDAR")
    path.write_bytes(("\r\n".join(_fold(x) for x in L) + "\r\n").encode("utf-8"))


def materials_md(t: Table, scores: dict) -> str:
    L = ["# 材料清单", "", "> 来源：你的选校表（每行的官网链接和查询日期），要交的材料照「要交的材料」列；打勾用 [x]。以学校官网为准。", ""]
    mx = max((s.letters for s in t.schools), default=0)
    if mx:
        L += ["## 推荐信", "", f"最多的项目要 {mx} 封，至少找 {mx} 位推荐人："]
        for k in range(1, mx + 1):
            xs = [s for s in t.schools if s.letters >= k]
            L.append(f"- 第 {k} 位推荐人：要给 {len(xs)} 个项目交（{'、'.join(s.name for s in xs)}）")
        L += ["", "推荐信由推荐人本人修改、用自己的邮箱提交；可以先把「推荐人素材表」发给他们。", ""]
    fees = {}
    for s in t.schools:
        if s.fee is not None and s.cur:
            fees[s.cur] = fees.get(s.cur, Decimal(0)) + s.fee
    if fees:
        line = "申请费合计：" + "，".join(f"{fmt(v)} {k}" for k, v in sorted(fees.items()))
        cny = [v * (Decimal(1) if k == "CNY" else t.rates[k]) for k, v in fees.items() if k == "CNY" or k in t.rates]
        if len(cny) == len(fees):
            line += f"，约 {yuan(sum(cny))} 元（按你给的汇率）"
        L += [line, ""]
    tests = sorted({test_of(s.d.get("语言考试", "")) for s in t.schools} - {None})
    for s in t.schools:
        L += [f"## {s.name}", "", f"截止：{bj_label(s.bj)}（北京时间）" if s.bj else "截止：没算出来（先改选校表）", ""]
        items = [x.strip() for x in re.split(r"[、，,；;/\n]+", s.d.get("要交的材料", "")) if x.strip()]
        for x in items:
            L.append(f"- [ ] {x}")
        if s.letters:
            L.append(f"- [ ] 推荐信 {s.letters} 封")
        tst = test_of(s.d.get("语言考试", ""))
        if tst:
            L.append(f"- [ ] {tst}成绩送分（送到要多久去考试官网查，按那个时间往前排）")
        if s.fee is not None:
            L.append(f"- [ ] 交申请费 {fmt(s.fee)} {s.cur or ''}".rstrip())
        if not items and not s.letters:
            L.append("- [ ] 选校表里没填要交的材料：到官网看一下，补进「要交的材料」")
        L.append("")
    if tests:
        L += ["## 语言成绩", "", *[f"- [ ] {x}：成绩送分要多久、送几所要不要另交钱，去考试官网查" for x in tests], ""]
    L += ["## 签证", "", "- [ ] 拿到录取后，到目标国家或地区的使馆、签证官网查材料清单和预约时间（规则常变，以官网为准）", ""]
    return "\n".join(L)


def write_timeline(t: Table, folder: Path, today: dt.date, steps: list[Step], scores: dict) -> tuple[Path, Path, Path]:
    xl = folder / "申请时间表.xlsx"
    _xlsx(xl, [("申请时间表", TIMELINE_HEAD, timeline_rows(steps), (14, 6, 30, 16, 60))])
    ics = folder / "申请时间表.ics"
    write_ics(ics, steps, today)
    md = folder / "材料清单.md"
    md.write_text(materials_md(t, scores), encoding="utf-8")
    return xl, ics, md
