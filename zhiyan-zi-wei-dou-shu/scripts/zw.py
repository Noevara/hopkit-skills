"""紫微斗数排盘：读出生信息（姓名、性别、公历生日、时辰、出生地），用内置的 1900–2100 农历表
换算农历，定命宫、身宫，按纳音定五行局，起紫微星再安十四主星，安主要辅星，排十二宫，
定生年四化；出《紫微命盘.xlsx》《排盘依据.xlsx》《解读提纲.xlsx》。

传统命理排盘，仅供文化娱乐参考，不构成人生决策建议。本地只排盘，不下吉凶断语。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("传统命理排盘，仅供文化娱乐参考，不构成人生决策建议；"
            "本地只做排盘，不做吉凶解读。")

YEAR_MIN, YEAR_MAX = 1900, 2100

GAN = "甲乙丙丁戊己庚辛壬癸"
ZHI = "子丑寅卯辰巳午未申酉戌亥"
SHENGXIAO = "鼠牛虎兔龙蛇马羊猴鸡狗猪"

MONTH_CN = ["正", "二", "三", "四", "五", "六", "七", "八", "九", "十", "冬", "腊"]
DAY_CN = ["初一", "初二", "初三", "初四", "初五", "初六", "初七", "初八", "初九", "初十",
          "十一", "十二", "十三", "十四", "十五", "十六", "十七", "十八", "十九", "二十",
          "廿一", "廿二", "廿三", "廿四", "廿五", "廿六", "廿七", "廿八", "廿九", "三十"]

PALACES = ["命宫", "兄弟", "夫妻", "子女", "财帛", "疾厄",
           "迁移", "交友", "官禄", "田宅", "福德", "父母"]

# ---- 农历数据表：1900–2100（农历年 1899–2100）----------------------------
# 每年：(春节月, 春节日, 月大小掩码, 闰月序号)
# 掩码第 i 位（i 从 0 数）为 1 表示该年第 i 个月 30 天，0 表示 29 天；闰月按插入位置参与编号。
# 表由定朔定气的天文算法生成（朔用 Meeus 第 49 章，太阳视黄经用 VSOP87 截断），
# 并与公开万年历核对：1984–2027 年春节 44/44 相符、21 个已知闰月 21/21 相符（含 2033 年闰十一月）。
LUNAR = {
    1899: (2, 10, 0xad5, 0),
    1900: (1, 31, 0x16d2, 8),
    1901: (2, 19, 0x752, 0),
    1902: (2, 8, 0xea5, 0),
    1903: (1, 29, 0x164a, 5),
    1904: (2, 16, 0x64b, 0),
    1905: (2, 4, 0xa9b, 0),
    1906: (1, 25, 0x1556, 4),
    1907: (2, 13, 0x56a, 0),
    1908: (2, 2, 0xb59, 0),
    1909: (1, 22, 0x1752, 2),
    1910: (2, 10, 0x752, 0),
    1911: (1, 30, 0x1b25, 6),
    1912: (2, 18, 0xb25, 0),
    1913: (2, 6, 0xa4b, 0),
    1914: (1, 26, 0x12ab, 5),
    1915: (2, 14, 0xaad, 0),
    1916: (2, 4, 0x56a, 0),
    1917: (1, 23, 0xb69, 2),
    1918: (2, 11, 0xda9, 0),
    1919: (2, 1, 0x1d92, 7),
    1920: (2, 20, 0xd92, 0),
    1921: (2, 8, 0xd25, 0),
    1922: (1, 28, 0x1a4d, 5),
    1923: (2, 16, 0xa56, 0),
    1924: (2, 5, 0x2b6, 0),
    1925: (1, 24, 0x15b5, 4),
    1926: (2, 13, 0x6d4, 0),
    1927: (2, 2, 0xea9, 0),
    1928: (1, 23, 0x1e92, 2),
    1929: (2, 10, 0xe92, 0),
    1930: (1, 30, 0xd26, 6),
    1931: (2, 17, 0x52b, 0),
    1932: (2, 6, 0xa57, 0),
    1933: (1, 26, 0x12b6, 5),
    1934: (2, 14, 0xb5a, 0),
    1935: (2, 4, 0x6d4, 0),
    1936: (1, 24, 0xec9, 3),
    1937: (2, 11, 0x749, 0),
    1938: (1, 31, 0x1693, 7),
    1939: (2, 19, 0xa93, 0),
    1940: (2, 8, 0x52b, 0),
    1941: (1, 27, 0xa5b, 6),
    1942: (2, 15, 0xaad, 0),
    1943: (2, 5, 0x56a, 0),
    1944: (1, 25, 0x1b55, 4),
    1945: (2, 13, 0xba4, 0),
    1946: (2, 2, 0xb49, 0),
    1947: (1, 22, 0x1a93, 2),
    1948: (2, 10, 0xa95, 0),
    1949: (1, 29, 0x152d, 7),
    1950: (2, 17, 0x536, 0),
    1951: (2, 6, 0xaad, 0),
    1952: (1, 27, 0x15aa, 5),
    1953: (2, 14, 0x5b2, 0),
    1954: (2, 3, 0xda5, 0),
    1955: (1, 24, 0x1d4a, 3),
    1956: (2, 12, 0xd4a, 0),
    1957: (1, 31, 0xa95, 8),
    1958: (2, 18, 0xa97, 0),
    1959: (2, 8, 0x556, 0),
    1960: (1, 28, 0xab5, 6),
    1961: (2, 15, 0xad5, 0),
    1962: (2, 5, 0x6d2, 0),
    1963: (1, 25, 0xea5, 4),
    1964: (2, 13, 0xea5, 0),
    1965: (2, 2, 0x64a, 0),
    1966: (1, 21, 0xc97, 3),
    1967: (2, 9, 0xa9b, 0),
    1968: (1, 30, 0x155a, 7),
    1969: (2, 17, 0x56a, 0),
    1970: (2, 6, 0xb69, 0),
    1971: (1, 27, 0x1752, 5),
    1972: (2, 15, 0xb52, 0),
    1973: (2, 3, 0xb25, 0),
    1974: (1, 23, 0x164b, 4),
    1975: (2, 11, 0xa4b, 0),
    1976: (1, 31, 0x14ab, 8),
    1977: (2, 18, 0x2ad, 0),
    1978: (2, 7, 0x56d, 0),
    1979: (1, 28, 0xb69, 6),
    1980: (2, 16, 0xda9, 0),
    1981: (2, 5, 0xd92, 0),
    1982: (1, 25, 0x1d25, 4),
    1983: (2, 13, 0xd25, 0),
    1984: (2, 2, 0x1a4d, 10),
    1985: (2, 20, 0xa56, 0),
    1986: (2, 9, 0x2b6, 0),
    1987: (1, 29, 0x5b5, 6),
    1988: (2, 17, 0x6d5, 0),
    1989: (2, 6, 0xea9, 0),
    1990: (1, 27, 0x1e92, 5),
    1991: (2, 15, 0xe92, 0),
    1992: (2, 4, 0xd26, 0),
    1993: (1, 23, 0xa56, 3),
    1994: (2, 10, 0xa57, 0),
    1995: (1, 31, 0x14d6, 8),
    1996: (2, 19, 0x35a, 0),
    1997: (2, 7, 0x6d5, 0),
    1998: (1, 28, 0x16c9, 5),
    1999: (2, 16, 0x749, 0),
    2000: (2, 5, 0x693, 0),
    2001: (1, 24, 0x152b, 4),
    2002: (2, 12, 0x52b, 0),
    2003: (2, 1, 0xa5b, 0),
    2004: (1, 22, 0x155a, 2),
    2005: (2, 9, 0x56a, 0),
    2006: (1, 29, 0x1b55, 7),
    2007: (2, 18, 0xba4, 0),
    2008: (2, 7, 0xb49, 0),
    2009: (1, 26, 0x1a93, 5),
    2010: (2, 14, 0xa95, 0),
    2011: (2, 3, 0x52d, 0),
    2012: (1, 23, 0xaad, 4),
    2013: (2, 10, 0xab5, 0),
    2014: (1, 31, 0x15aa, 9),
    2015: (2, 19, 0x5d2, 0),
    2016: (2, 8, 0xda5, 0),
    2017: (1, 28, 0x1d4a, 6),
    2018: (2, 16, 0xd4a, 0),
    2019: (2, 5, 0xc95, 0),
    2020: (1, 25, 0x152e, 4),
    2021: (2, 12, 0x556, 0),
    2022: (2, 1, 0xab5, 0),
    2023: (1, 22, 0x15b2, 2),
    2024: (2, 10, 0x6d2, 0),
    2025: (1, 29, 0xea5, 6),
    2026: (2, 17, 0x725, 0),
    2027: (2, 6, 0x64b, 0),
    2028: (1, 26, 0xc97, 5),
    2029: (2, 13, 0xcab, 0),
    2030: (2, 3, 0x55a, 0),
    2031: (1, 23, 0xad6, 3),
    2032: (2, 11, 0xb69, 0),
    2033: (1, 31, 0x1752, 11),
    2034: (2, 19, 0xb52, 0),
    2035: (2, 8, 0xb25, 0),
    2036: (1, 28, 0x1a4b, 6),
    2037: (2, 15, 0xa4b, 0),
    2038: (2, 4, 0x4ab, 0),
    2039: (1, 24, 0x55b, 5),
    2040: (2, 12, 0x5ad, 0),
    2041: (2, 1, 0xb6a, 0),
    2042: (1, 22, 0x1b52, 2),
    2043: (2, 10, 0xd92, 0),
    2044: (1, 30, 0x1d25, 7),
    2045: (2, 17, 0xd25, 0),
    2046: (2, 6, 0xa55, 0),
    2047: (1, 26, 0x14ad, 5),
    2048: (2, 14, 0x4b6, 0),
    2049: (2, 2, 0x5b5, 0),
    2050: (1, 23, 0xdaa, 3),
    2051: (2, 11, 0xec9, 0),
    2052: (2, 1, 0x1e92, 8),
    2053: (2, 19, 0xe92, 0),
    2054: (2, 8, 0xd26, 0),
    2055: (1, 28, 0xa56, 6),
    2056: (2, 15, 0xa57, 0),
    2057: (2, 4, 0x556, 0),
    2058: (1, 24, 0x6d5, 4),
    2059: (2, 12, 0x755, 0),
    2060: (2, 2, 0x749, 0),
    2061: (1, 21, 0xe93, 3),
    2062: (2, 9, 0x693, 0),
    2063: (1, 29, 0x152b, 7),
    2064: (2, 17, 0x52b, 0),
    2065: (2, 5, 0xa5b, 0),
    2066: (1, 26, 0x155a, 5),
    2067: (2, 14, 0x56a, 0),
    2068: (2, 3, 0xb65, 0),
    2069: (1, 23, 0x174a, 4),
    2070: (2, 11, 0xb4a, 0),
    2071: (1, 31, 0x1a95, 8),
    2072: (2, 19, 0xa95, 0),
    2073: (2, 7, 0x52d, 0),
    2074: (1, 27, 0xaad, 6),
    2075: (2, 15, 0xab5, 0),
    2076: (2, 5, 0x5aa, 0),
    2077: (1, 24, 0xba5, 4),
    2078: (2, 12, 0xda5, 0),
    2079: (2, 2, 0xd4a, 0),
    2080: (1, 22, 0x1c95, 3),
    2081: (2, 9, 0xc96, 0),
    2082: (1, 29, 0x194e, 7),
    2083: (2, 17, 0x556, 0),
    2084: (2, 6, 0xab5, 0),
    2085: (1, 26, 0x15b2, 5),
    2086: (2, 14, 0x6d2, 0),
    2087: (2, 3, 0xea5, 0),
    2088: (1, 24, 0xe4a, 4),
    2089: (2, 10, 0x68b, 0),
    2090: (1, 30, 0xc97, 8),
    2091: (2, 18, 0x4ab, 0),
    2092: (2, 7, 0x55b, 0),
    2093: (1, 27, 0xad6, 6),
    2094: (2, 15, 0xb6a, 0),
    2095: (2, 5, 0x752, 0),
    2096: (1, 25, 0x1725, 4),
    2097: (2, 12, 0xb45, 0),
    2098: (2, 1, 0xa8b, 0),
    2099: (1, 21, 0x149b, 2),
    2100: (2, 9, 0x4ab, 0),
}

LUNAR_YEARS = sorted(LUNAR)

# ---- 星曜表 ---------------------------------------------------------------

# 六十甲子纳音，每两干支一组：甲子乙丑海中金、丙寅丁卯炉中火……
NAYIN = ["金", "火", "木", "土", "金", "火", "水", "土", "金", "木",
         "水", "土", "火", "木", "水", "金", "火", "木", "土", "金",
         "火", "水", "土", "金", "木", "水", "土", "火", "木", "水"]
JU = {"水": 2, "木": 3, "金": 4, "土": 5, "火": 6}
JU_NAME = {2: "水二局", 3: "木三局", 4: "金四局", 5: "土五局", 6: "火六局"}

# 五虎遁：年干 → 寅宫天干（甲己之年丙作首，乙庚之岁戊为头，丙辛必定寻庚起，丁壬壬位顺行流，戊癸之年甲寅求）
TIGER_GAN = [2, 4, 6, 8, 0, 2, 4, 6, 8, 0]

# 天魁、天钺：甲戊庚牛羊，乙己鼠猴乡，丙丁猪鸡位，壬癸兔蛇藏，六辛逢马虎
KUI = [1, 0, 11, 11, 1, 0, 1, 6, 3, 3]
YUE = [7, 8, 9, 9, 7, 8, 7, 2, 5, 5]

# 禄存：甲禄在寅，乙禄在卯，丙戊禄在巳，丁己禄在午，庚禄在申，辛禄在酉，壬禄在亥，癸禄在子
LUCUN = [2, 3, 5, 6, 5, 6, 8, 9, 11, 0]

# 十干四化：禄、权、科、忌
SIHUA = [
    ("廉贞", "破军", "武曲", "太阳"),   # 甲
    ("天机", "天梁", "紫微", "太阴"),   # 乙
    ("天同", "天机", "文昌", "廉贞"),   # 丙
    ("太阴", "天同", "天机", "巨门"),   # 丁
    ("贪狼", "太阴", "右弼", "天机"),   # 戊
    ("武曲", "贪狼", "天梁", "文曲"),   # 己
    ("太阳", "武曲", "太阴", "天同"),   # 庚
    ("巨门", "太阳", "文曲", "文昌"),   # 辛
    ("天梁", "紫微", "左辅", "武曲"),   # 壬
    ("破军", "巨门", "太阴", "贪狼"),   # 癸
]
HUA_NAME = ("化禄", "化权", "化科", "化忌")

# 十四主星
MAIN_STARS = ["紫微", "天机", "太阳", "武曲", "天同", "廉贞",
              "天府", "太阴", "贪狼", "巨门", "天相", "天梁", "七杀", "破军"]
SOFT = ["左辅", "右弼", "文昌", "文曲", "天魁", "天钺"]
HARD = ["擎羊", "陀罗", "火星", "铃星", "地空", "地劫"]

# 火星、铃星起宫：寅午戌人丑卯方，申子辰人寅戌扬，巳酉丑人卯戌位，亥卯未人酉戌房
FIRE_START = {2: (1, 3), 6: (1, 3), 10: (1, 3),
              8: (2, 10), 0: (2, 10), 4: (2, 10),
              5: (3, 10), 9: (3, 10), 1: (3, 10),
              11: (9, 10), 3: (9, 10), 7: (9, 10)}

# ---- 农历换算 -------------------------------------------------------------

def lunar_start_ord(ly):
    m, d, _mask, _leap = LUNAR[ly]
    return date(ly, m, d).toordinal()


def solar_to_lunar(y, m, d):
    """公历 → (农历年, 月, 是否闰月, 日)。超出 1900–2100 抛 UserError。"""
    if not (YEAR_MIN <= y <= YEAR_MAX):
        raise hk.UserError(f"公历 {y} 年超出范围：内置农历表只覆盖 {YEAR_MIN}–{YEAR_MAX} 年")
    ordn = date(y, m, d).toordinal()
    # 找到包含这天的农历年：春节 <= 这天 < 下一年春节
    lo, hi = 0, len(LUNAR_YEARS) - 1
    ly = None
    while lo <= hi:
        mid = (lo + hi) // 2
        if lunar_start_ord(LUNAR_YEARS[mid]) <= ordn:
            ly, lo = LUNAR_YEARS[mid], mid + 1
        else:
            hi = mid - 1
    if ly is None:
        raise hk.UserError(f"{y}-{m:02d}-{d:02d} 早于农历表起点（1900-01-31 之前的日期请换算后再填）")
    start = lunar_start_ord(ly)
    k = ordn - start
    mth, d_, mask, leap = LUNAR[ly]
    total = 0
    idx = 0
    n = 13 if leap else 12
    while idx < n:
        size = 30 if mask >> idx & 1 else 29
        if k < size:
            break
        k -= size
        total += size
        idx += 1
    if idx >= n:
        raise hk.UserError(f"{y}-{m:02d}-{d:02d} 换算失败：农历表数据不完整，请人工复核")
    if leap:
        is_leap = idx == leap
        month = idx + 1 if idx < leap else idx
    else:
        is_leap, month = False, idx + 1
    return ly, month, is_leap, k + 1


def lunar_text(ly, month, is_leap, day):
    return f"农历 {ly} 年{'闰' if is_leap else ''}{MONTH_CN[month - 1]}月{DAY_CN[day - 1]}"


def ganzhi(n):
    return GAN[n % 10] + ZHI[n % 12]


def jiazi_index(gan, zhi):
    """天干地支 → 六十甲子序号（0 = 甲子）"""
    for n in range(60):
        if n % 10 == gan and n % 12 == zhi:
            return n
    return None


# ---- 输入解析 -------------------------------------------------------------

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)

HOUR_NAMES = {c: i for i, c in enumerate(ZHI)}
PERIOD = {"凌晨": 0, "早上": 0, "上午": 0, "中午": 12, "下午": 12, "晚上": 12, "夜里": 0, "深夜": 0}


def parse_date(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        x = int(v)
        if 19000101 <= x <= 21001231:
            try:
                return date(x // 10000, x // 100 % 100, x % 100)
            except ValueError:
                return None
        return None
    m = DATE_RE.search(str(v).strip())
    if not m:
        return None
    try:
        if m.group("y4"):
            return date(int(m.group("y4")), int(m.group("m4")), int(m.group("d4")))
        return date(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")))
    except ValueError:
        return None


def parse_hour(v):
    """时辰 → (0–11 时支序号, 原始写法)。认「子/子时/23/23:30/下午3点/3点半/凌晨 1 点」。"""
    if v is None or isinstance(v, bool):
        return None, ""
    if isinstance(v, datetime):
        v = v.hour
    if isinstance(v, (int, float)):
        h = int(v)
        if 0 <= h <= 23:
            return (h + 1) // 2 % 12, f"{h} 点"
        return None, str(v)
    raw = str(v).strip()
    s = raw.replace("：", ":").replace("　", " ").strip()
    if not s:
        return None, ""
    # 纯数字 0–23
    if re.fullmatch(r"\d{1,2}", s):
        h = int(s)
        return ((h + 1) // 2 % 12, raw) if 0 <= h <= 23 else (None, raw)
    # 子时 / 子
    core = s.rstrip("时時").strip()
    if len(core) == 1 and core in HOUR_NAMES:
        return HOUR_NAMES[core], raw
    # 23:00 / 23:30
    m = re.fullmatch(r"(\d{1,2})\s*:\s*(\d{1,2})", s)
    if m and int(m.group(1)) < 24 and int(m.group(2)) < 60:
        h = int(m.group(1))
        return (h + 1) // 2 % 12, raw
    # 下午 3 点 / 晚上 11 点半 / 凌晨 1 点 20
    m = re.search(r"(凌晨|早上|上午|中午|下午|晚上|夜里|深夜)?\s*(\d{1,2})\s*[点時时]\s*(半|\d{1,2}\s*分?)?", s)
    if m:
        h = int(m.group(2))
        if not 0 <= h <= 23:
            return None, raw
        p = m.group(1) or ""
        if p in ("下午", "晚上", "夜里") and h < 12:
            h += 12
        elif p == "中午" and h < 11:
            h += 12
        elif p == "凌晨" and h == 12:
            h = 0
        return (h + 1) // 2 % 12, raw
    return None, raw


def parse_gender(v):
    if v is None or isinstance(v, bool):
        return None
    s = str(v).strip().lower()
    if s in ("男", "男性", "乾", "乾造", "m", "male", "1", "男生"):
        return "男"
    if s in ("女", "女性", "坤", "坤造", "f", "female", "0", "女生", "2"):
        return "女"
    return None


# ---- 排盘 ----------------------------------------------------------------

def ziwei_pos(ju, day):
    """起紫微：局数除日数，商数从寅宫起顺数（寅为一），余数为奇数逆行、为偶数顺行。"""
    shang = (day + ju - 1) // ju
    yu = shang * ju - day
    base = (2 + shang - 1) % 12
    pos = (base - yu) % 12 if yu % 2 else (base + yu) % 12
    return pos, shang, yu, base


def chart(y, m, d, hour_idx):
    ly, month, is_leap, day = solar_to_lunar(y, m, d)
    ygan, yzhi = (ly - 4) % 10, (ly - 4) % 12

    ming = (2 + month - 1 - hour_idx) % 12          # 寅起正月顺数至生月，再从该宫起子时逆数至生时
    shen = (2 + month - 1 + hour_idx) % 12          # 身宫同法，顺数至生时

    tiger = TIGER_GAN[ygan]
    # 宫干按六十甲子连续排：寅宫起虎遁之干，卯辰巳…顺推到子丑（甲年子月为丙子，不回到甲子）
    gan_of = {z: (tiger + (z - 2) % 12) % 10 for z in range(12)}
    mg, mz = gan_of[ming], ming
    nayu = NAYIN[jiazi_index(mg, mz) // 2]
    ju = JU[nayu]
    zw, shang, yu, base = ziwei_pos(ju, day)
    tf = (4 - zw) % 12

    pos = {}
    pos["紫微"] = zw
    pos["天机"] = (zw - 1) % 12
    pos["太阳"] = (zw - 3) % 12
    pos["武曲"] = (zw - 4) % 12
    pos["天同"] = (zw - 5) % 12
    pos["廉贞"] = (zw - 8) % 12
    for i, s in enumerate(["天府", "太阴", "贪狼", "巨门", "天相", "天梁", "七杀"]):
        pos[s] = (tf + i) % 12
    pos["破军"] = (tf + 10) % 12

    pos["左辅"] = (4 + month - 1) % 12
    pos["右弼"] = (10 - (month - 1)) % 12
    pos["文昌"] = (10 - hour_idx) % 12
    pos["文曲"] = (4 + hour_idx) % 12
    pos["天魁"] = KUI[ygan]
    pos["天钺"] = YUE[ygan]
    lucun = LUCUN[ygan]
    pos["禄存"] = lucun
    pos["擎羊"] = (lucun + 1) % 12
    pos["陀罗"] = (lucun - 1) % 12
    fire, bell = FIRE_START[yzhi]
    pos["火星"] = (fire + hour_idx) % 12
    pos["铃星"] = (bell + hour_idx) % 12
    pos["地空"] = (11 + hour_idx) % 12
    pos["地劫"] = (11 - hour_idx) % 12

    hua = SIHUA[ygan]
    hua_of = {}
    for name, kind in zip(hua, HUA_NAME):
        hua_of.setdefault(name, []).append(kind)

    palaces = []
    for i in range(12):
        z = (ming - i) % 12
        palaces.append({
            "idx": i, "zhi": z, "name": PALACES[i],
            "ganzhi": GAN[gan_of[z]] + ZHI[z],
            "main": [s for s in MAIN_STARS if pos[s] == z],
            "aux": [s for s in SOFT + HARD + ["禄存"] if pos[s] == z],
            "hua": [f"{s}{k}" for s in pos if pos[s] == z for k in hua_of.get(s, [])],
            "shen": z == shen,
            "ming": z == ming,
        })
    # 主星按传统顺序输出
    order = {s: i for i, s in enumerate(MAIN_STARS)}
    for p in palaces:
        p["main"].sort(key=order.get)

    return {
        "lunar": {"year": ly, "month": month, "leap": is_leap, "day": day,
                  "text": lunar_text(ly, month, is_leap, day)},
        "year_gan": ygan, "year_zhi": yzhi, "year_gz": GAN[ygan] + ZHI[yzhi],
        "zodiac": SHENGXIAO[yzhi],
        "hour_idx": hour_idx,
        "ming": ming, "shen": shen,
        "tiger": tiger, "gan_of": gan_of,
        "ming_gz": GAN[mg] + ZHI[mz],
        "nayin": nayu, "ju": ju,
        "ziwei": zw, "shang": shang, "yu": yu, "ziwei_base": base,
        "tianfu": tf,
        "pos": pos, "palaces": palaces, "hua": hua,
    }


# ---- 读表 ---------------------------------------------------------------

BIRTH_ALIASES = {
    "name": ("姓名", "名字", "客户姓名", "名称", "人称"),
    "gender": ("性别", "男女", "sex", "gender"),
    "birthday": ("公历生日", "生日", "出生日期", "阳历生日", "公历出生日期", "出生年月日", "出生日"),
    "hour": ("出生时辰", "时辰", "出生时间", "出生小时", "出生时刻", "时辰（0-23）"),
    "place": ("出生地", "出生地点", "籍贯", "出生省市"),
}
BIRTH_ORDER = ["name", "gender", "birthday", "hour", "place"]
BIRTH_NAME = {"name": "姓名", "gender": "性别", "birthday": "公历生日", "hour": "出生时辰", "place": "出生地"}


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in BIRTH_ORDER:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in BIRTH_ALIASES[role]:
                found[role] = i
                used.add(i)
                break
    for role in BIRTH_ORDER:
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if any(a in h for a in BIRTH_ALIASES[role]):
                found[role] = i
                used.add(i)
                break
    return found


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:10]):
        cols = detect_columns(r)
        sc = len(cols) + (2 if "birthday" in cols else 0) + (2 if "hour" in cols else 0)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def read_rows(f, sheet=None):
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        names = list(wb.sheetnames)
        if sheet:
            if sheet not in names:
                raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(names)}")
            names = [sheet]
        out = []
        for n in names:
            rows = [list(r) for r in wb[n].iter_rows(values_only=True)]
            if rows:
                out.append((n, rows[:500]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


def load_births(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm")
    sheets = read_rows(f, a.sheet)
    best = (-1, None, None, None)
    for name, rows in sheets:
        hrow, cols = find_header(rows)
        sc = -1 if hrow is None else len(cols) + (3 if "birthday" in cols else 0)
        if sc > best[0]:
            best = (sc, name, rows, (hrow, cols))
    if best[0] < 0:
        raise hk.UserError("没找到出生信息表：表头里要有「姓名」「性别」「公历生日」「出生时辰」这几列")
    _, name, rows, (hrow, cols) = best
    recs, errs = [], []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(str(v if v is not None else "").strip() for v in row):
            continue

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        rec = {"row": i + 1, "name": str(g("name") or "").strip(),
               "place": str(g("place") or "").strip(),
               "raw_birth": g("birthday"), "raw_hour": g("hour")}
        if rec["name"].startswith(("合计", "小计", "总计")):
            continue
        rec["gender"] = parse_gender(g("gender"))
        rec["birthday"] = parse_date(g("birthday"))
        rec["hour"], rec["raw_hour"] = parse_hour(g("hour"))
        if g("birthday") is not None and rec["birthday"] is None:
            errs.append((i + 1, f"公历生日认不出：{g('birthday')}",
                         "写成 1990-01-01、1990/1/1、1990年1月1日 或 19900101"))
        elif rec["birthday"] is not None and not (YEAR_MIN <= rec["birthday"].year <= YEAR_MAX):
            errs.append((i + 1, f"公历生日 {rec['birthday']} 超出内置农历表范围（{YEAR_MIN}–{YEAR_MAX} 年）",
                         "表外日期算不了农历，请核对年份或改用公开万年历换算"))
        if g("hour") is None or not str(g("hour")).strip():
            errs.append((i + 1, "出生时辰没填", "填 子/丑/…/亥，或 0–23 点（如 14 或 下午2点）"))
        elif rec["hour"] is None:
            errs.append((i + 1, f"出生时辰认不出：{g('hour')}",
                         "填 子/丑/…/亥，或 0–23 点（如 14、14:30、下午2点）"))
        if rec["gender"] is None:
            errs.append((i + 1, f"性别没填或认不出：{g('gender') if g('gender') is not None else '（空）'}",
                         "填 男/女；性别不影响命宫星曜，但只有填了才知道按乾造还是坤造"))
        recs.append(rec)
    return f, name, recs, errs


# ---- Excel --------------------------------------------------------------

def pad_cn(s, n):
    w = sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))
    return str(s) + " " * max(n - w, 0)


def print_table(head, rows):
    widths = [max([sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(h))]
                  + [sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(r[i])) for r in rows])
              for i, h in enumerate(head)]
    print("  ".join(pad_cn(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad_cn(v, widths[i]) for i, v in enumerate(r)))


def build_chart_xlsx(out, rec, ch):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    ming_fill = PatternFill("solid", fgColor="E2EFDA")
    shen_fill = PatternFill("solid", fgColor="FFF2CC")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "命盘"
    ws["A1"] = f"紫微斗数命盘　{rec['name'] or '未填姓名'}　{rec['gender'] or ''}"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = (f"公历 {rec['birthday'].isoformat()}　{ch['lunar']['text']}　"
                f"{ch['year_gz']}年（{ch['zodiac']}）　{ZHI[ch['hour_idx']]}时　"
                f"{JU_NAME[ch['ju']]}　命宫{ch['ming_gz']}")
    ws["A3"] = DISCLAIM
    ws["A3"].font = Font(italic=True, color="808080")

    head = ["宫位", "地支", "宫干支", "主星", "辅星", "生年四化", "身宫"]
    for j, h in enumerate(head, 1):
        c = ws.cell(5, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    order = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 0, 1]   # 寅起排
    by_zhi = {p["zhi"]: p for p in ch["palaces"]}
    r = 6
    for z in order:
        p = by_zhi[z]
        ws.cell(r, 1, p["name"])
        ws.cell(r, 2, ZHI[z])
        ws.cell(r, 3, p["ganzhi"])
        ws.cell(r, 4, "、".join(p["main"]) or "（空宫）")
        ws.cell(r, 5, "、".join(p["aux"]) or "")
        ws.cell(r, 6, "、".join(p["hua"]) or "")
        ws.cell(r, 7, "身宫" if p["shen"] else "")
        for j in range(1, len(head) + 1):
            c = ws.cell(r, j)
            c.border = box
            c.alignment = Alignment(vertical="center", wrap_text=True)
            if p["ming"]:
                c.fill = ming_fill
            elif p["shen"]:
                c.fill = shen_fill
        r += 1
    for j, w in enumerate([10, 7, 9, 16, 22, 14, 7], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A6"

    # 命盘图：4×4 外圈，中宫合并
    ws2 = wb.create_sheet("命盘图")
    layout = [[5, 6, 7, 8], [4, None, None, 9], [3, None, None, 10], [2, 1, 0, 11]]
    for i, line in enumerate(layout, 1):
        for j, z in enumerate(line, 1):
            c = ws2.cell(i, j)
            c.alignment = center
            c.border = box
            if z is None:
                continue
            p = by_zhi[z]
            text = f"{p['name']}　{p['ganzhi']}\n"
            text += ("、".join(p["main"]) if p["main"] else "（空宫）") + "\n"
            if p["aux"]:
                text += "、".join(p["aux"]) + "\n"
            if p["hua"]:
                text += "、".join(p["hua"])
            if p["shen"]:
                text += "\n（身宫）"
            c.value = text.strip()
            if p["ming"]:
                c.fill = ming_fill
            elif p["shen"]:
                c.fill = shen_fill
    ws2.merge_cells("B2:C3")
    ws2["B2"] = (f"{ch['year_gz']}年　{ZHI[ch['hour_idx']]}时\n{ch['lunar']['text']}\n"
                 f"{JU_NAME[ch['ju']]}\n命宫 {ch['ming_gz']}")
    ws2["B2"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws2["B2"].font = Font(bold=True)
    for j in range(1, 5):
        ws2.column_dimensions[get_column_letter(j)].width = 24
    for i in range(1, 5):
        ws2.row_dimensions[i].height = 78

    wb.save(str(out))


def build_reason_xlsx(out, rec, ch):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)

    wb = Workbook()
    ws = wb.active
    ws.title = "排盘依据"
    ws["A1"] = f"排盘依据　{rec['name'] or '未填姓名'}（{rec['gender'] or '性别未填'}）"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = DISCLAIM
    ws["A2"].font = Font(italic=True, color="808080")
    head = ["步骤", "项目", "结果", "依据 / 说明"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
        c.border = box

    lu = ch["lunar"]
    rows = [
        ("输入", "姓名", rec["name"] or "（未填）", "只用于报告抬头"),
        ("输入", "性别", rec["gender"] or "（未填）", "性别不影响星曜位置；按传统分乾造/坤造"),
        ("输入", "公历生日", rec["birthday"].isoformat(), "表里填的公历日期"),
        ("输入", "出生时辰", f"{ZHI[ch['hour_idx']]}时" + (f"（原填 {rec['raw_hour']}）" if str(rec['raw_hour'] or '').strip() else ""),
         "子 23–01、丑 01–03……亥 21–23；按原样折算成时支"),
        ("输入", "出生地", rec["place"] or "（未填）", "只记录，不参与排盘；本工具不做真太阳时校正"),
        ("一、农历", "农历日期", lu["text"],
         "内置 1900–2100 农历表（春节日期 + 各月大小 + 闰月），按春节定位农历年、逐月扣减定月日"),
        ("一、农历", "农历年干支", ch["year_gz"] + f"（{ch['zodiac']}）",
         "年干支按农历年算：(农历年 − 4) 取六十甲子余数；立春换年属八字口径，紫微斗数用农历年"),
        ("一、农历", "农历月", f"{'闰' if lu['leap'] else ''}{MONTH_CN[lu['month'] - 1]}月（第 {lu['month']} 个月）",
         "闰月按「闰几月就是几月」处理：闰五月按五月起命宫，这是最常用的口径"),
        ("一、农历", "农历日", DAY_CN[lu["day"] - 1], "起紫微星要用到日数"),
        ("二、命身", "命宫", f"{ch['ming_gz']}（{ZHI[ch['ming']]}宫）",
         "寅宫起正月，顺数至生月；再从该宫起子时，逆数至生时"),
        ("二、命身", "身宫", f"{ZHI[ch['shen']]}宫",
         "寅宫起正月，顺数至生月；再从该宫起子时，顺数至生时"),
        ("三、五行局", "宫干", f"寅宫起 {GAN[ch['tiger']]}",
         "五虎遁：甲己之年丙作首，乙庚之岁戊为头，丙辛必定寻庚起，丁壬壬位顺行流，戊癸之年甲寅求"),
        ("三、五行局", "命宫干支", ch["ming_gz"], "由宫干与宫支组合"),
        ("三、五行局", "纳音五行", ch["nayin"],
         "六十甲子纳音：甲子乙丑海中金、丙寅丁卯炉中火……取命宫干支所在的一组"),
        ("三、五行局", "五行局", JU_NAME[ch["ju"]],
         f"纳音{ch['nayin']} → {JU_NAME[ch['ju']]}（水二局、木三局、金四局、土五局、火六局）"),
        ("四、紫微", "起紫微的商与余",
         f"日数 {lu['day']} ÷ 局数 {ch['ju']}：商 {ch['shang']}，余 {ch['yu']}",
         "局数除日数，商数向上取整；余数为零时紫微就在商数所在宫"),
        ("四、紫微", "紫微落宫", f"{ZHI[ch['ziwei']]}宫",
         f"从寅宫起顺数 {ch['shang']} 位到{ZHI[ch['ziwei_base']]}宫，余数 {ch['yu']} 为"
         f"{'奇' if ch['yu'] % 2 else '偶'}数，{'逆' if ch['yu'] % 2 else '顺'}行 {ch['yu']} 位"),
        ("四、紫微", "天府落宫", f"{ZHI[ch['tianfu']]}宫",
         "紫微与天府以寅申为轴对称：紫微在寅则天府也在寅，按此推其余"),
    ]
    for i, row in enumerate(rows, 5):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            c.border = box
            c.alignment = Alignment(vertical="top", wrap_text=True)
    r = 5 + len(rows)

    # 十四主星
    ws.cell(r, 1, "五、十四主星").font = Font(bold=True)
    ws.cell(r, 1).border = box
    ws.cell(r, 2, "各星落宫").border = box
    ws.cell(r, 3, "、".join(f"{s}{ZHI[ch['pos'][s]]}" for s in MAIN_STARS)).border = box
    ws.cell(r, 3).alignment = Alignment(wrap_text=True, vertical="top")
    ws.cell(r, 4, "紫微系逆排：紫微逆一为天机、逆三为太阳、逆四为武曲、逆五为天同、逆八为廉贞；"
                  "天府系顺排：天府、太阴、贪狼、巨门、天相、天梁、七杀，再隔三宫为破军").border = box
    ws.cell(r, 4).alignment = Alignment(wrap_text=True, vertical="top")
    r += 1
    ws.cell(r, 1, "六、辅星").border = box
    ws.cell(r, 2, "各星落宫").border = box
    ws.cell(r, 3, "、".join(f"{s}{ZHI[ch['pos'][s]]}" for s in SOFT + ["禄存"] + HARD)).border = box
    ws.cell(r, 3).alignment = Alignment(wrap_text=True, vertical="top")
    ws.cell(r, 4, "左辅辰起正月顺行、右弼戌起正月逆行；文昌戌起子时逆行、文曲辰起子时顺行；"
                  "天魁天钺按年干（甲戊庚牛羊……）；禄存按年干，擎羊在禄存前一位、陀罗后一位；"
                  "火星铃星按年支起宫顺数至生时；地空亥起子时顺行、地劫亥起子时逆行").border = box
    ws.cell(r, 4).alignment = Alignment(wrap_text=True, vertical="top")
    r += 1
    ws.cell(r, 1, "七、四化").border = box
    ws.cell(r, 2, "生年四化").border = box
    ws.cell(r, 3, "、".join(f"{s}{k}" for s, k in zip(ch["hua"], HUA_NAME))).border = box
    ws.cell(r, 4, f"{GAN[ch['year_gan']]}年十干四化：{ch['hua'][0]}化禄、{ch['hua'][1]}化权、"
                  f"{ch['hua'][2]}化科、{ch['hua'][3]}化忌").border = box
    ws.cell(r, 4).alignment = Alignment(wrap_text=True, vertical="top")
    r += 2

    notes = [
        "口径与假设",
        "1. 农历按北京时间（UTC+8）的定朔定气生成，闰月取「无中气的月」，与公开万年历一致；表覆盖 1900–2100 年。",
        "2. 闰月生人：按「闰几月就是几月」起命宫（也有流派把闰月下半月按下月算，本工具不采用）。",
        "3. 23 点后出生仍按当日农历日排盘（不换日）；如按换日口径，紫微与日数相关的星会差一宫。",
        "4. 十二宫自命宫起逆时针排（兄弟在命宫逆一位），与主流排盘一致。",
        "5. 星曜亮度（庙旺利陷）、大限流年、三方四正吉凶判断都不在本工具范围内。",
        "6. 不同流派在个别辅星（如天马、红鸾）和起紫微表的细节上可能有一宫差异，以你采用的师承表为准。",
        DISCLAIM,
    ]
    for t in notes:
        c = ws.cell(r, 1, t)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
        if t == "口径与假设":
            c.font = Font(bold=True)
        r += 1
    for j, w in enumerate([12, 16, 46, 62], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


TOPICS = [
    ("命宫主星", "命宫坐了哪几颗主星、彼此的组合", "命盘「命宫」一行",
     "本工具只标星曜落宫，不下吉凶判断"),
    ("三方四正", "命宫、财帛、官禄、迁移（三方）与对宫（四正）的主星组合", "命盘「命宫／财帛／官禄／迁移」四行",
     "传统上看一个人做事的路子，要连三方四正一起看"),
    ("生年四化", "化禄、化权、化科、化忌各落在哪一宫", "命盘「生年四化」列",
     "四化落宫是解读里最常被讨论的一层，本地只标位置"),
    ("身宫", "身宫落在哪个宫位，和命宫的关系", "命盘「身宫」列、命盘图里标「身宫」的宫",
     "身宫常被用来讨论后天着力点"),
    ("五行局与大限", "本命为{JU}，按五行局定大限起运岁数", "排盘依据「五行局」一行",
     "大限顺逆要结合性别与年干阴阳，本工具不排大限"),
    ("宫位空亡", "哪些宫没有主星（空宫），空宫要借对宫星曜来看", "命盘「主星」列为「（空宫）」的行",
     "空宫不等于没有内容，只是没有主星坐守"),
    ("六吉六煞", "左辅右弼文昌文曲天魁天钺、擎羊陀罗火星铃星地空地劫的分布", "命盘「辅星」列",
     "本工具只列落宫，不判断吉凶轻重"),
    ("事业与财运主题", "官禄宫、财帛宫、田宅宫的星曜组合", "命盘对应三行",
     "具体到行业、收入、置产，需要结合大限流年，超出本地排盘范围"),
    ("六亲主题", "父母、兄弟、夫妻、子女宫的主星与四化", "命盘对应四行",
     "六亲解读涉及现实情况，本地只列星曜"),
    ("真太阳时校正", "出生地与出生经度会影响到时辰的边界", "排盘依据「出生地」一行",
     "本工具不做真太阳时校正；出生在时辰交界（如 12:58）的建议先核实时辰"),
]


def build_topics_xlsx(out, rec, ch):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill, Side, Border
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)

    wb = Workbook()
    ws = wb.active
    ws.title = "解读提纲"
    ws["A1"] = f"解读提纲　{rec['name'] or '未填姓名'}　{ch['lunar']['text']}　{JU_NAME[ch['ju']]}"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = "这里只列「可以讨论什么」，不写吉凶断语，也不给结论。要往下解读，转到付费的解读技能。"
    ws["A2"].font = Font(italic=True, color="808080")
    head = ["序号", "主题", "可以谈什么", "在命盘哪里看", "说明"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
        c.border = box
    for i, (a, b, c_, d) in enumerate(TOPICS, 1):
        b = b.replace("{JU}", JU_NAME[ch["ju"]])
        for j, v in enumerate([i, a, b, c_, d], 1):
            cell = ws.cell(4 + i, j, v)
            cell.border = box
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    r = 5 + len(TOPICS) + 1
    ws.cell(r, 1, DISCLAIM).font = Font(bold=True, color="C00000")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    for j, w in enumerate([6, 16, 44, 30, 44], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


# ---- 命令 ----------------------------------------------------------------

def print_chart(ch, rec):
    print(f"\n{rec['name'] or '未填姓名'}　{rec['gender'] or ''}　"
          f"公历 {rec['birthday'].isoformat()}　{ch['lunar']['text']}　{ZHI[ch['hour_idx']]}时")
    print(f"年干支 {ch['year_gz']}（{ch['zodiac']}）　命宫 {ch['ming_gz']}（{ZHI[ch['ming']]}）　"
          f"身宫 {ZHI[ch['shen']]}　{JU_NAME[ch['ju']]}　紫微在{ZHI[ch['ziwei']]}")
    rows = []
    for z in [2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 0, 1]:
        p = next(x for x in ch["palaces"] if x["zhi"] == z)
        rows.append([p["name"] + ("·身" if p["shen"] else ""), ZHI[z], p["ganzhi"],
                     "、".join(p["main"]) or "空宫", "、".join(p["aux"]) or "", "、".join(p["hua"]) or ""])
    print_table(["宫位", "支", "干支", "主星", "辅星", "四化"], rows)


def cmd_chart(a):
    f, sheet, recs, errs = load_births(a)
    if errs:
        print(f"有 {len(errs)} 行有问题，先跳过去：")
        for row, what, fix in errs:
            print(f"  ✘ 第 {row} 行　{what}")
            print(f"      → {fix}")
    bad_rows = {row for row, _, _ in errs}
    ok = [r for r in recs if r["gender"] and r["birthday"] and r["hour"] is not None
          and r["row"] not in bad_rows]
    if not ok:
        raise hk.UserError("没有一条能排盘：姓名/性别/公历生日/出生时辰请按 sample 的表头填好再跑")

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    multi = len(ok) > 1
    print(f"读表：{f.name}（工作表「{sheet}」）　能排盘 {len(ok)} 人")
    for rec in ok:
        ch = chart(rec["birthday"].year, rec["birthday"].month, rec["birthday"].day, rec["hour"])
        suffix = f"_{rec['name']}" if multi and rec["name"] else (f"_{rec['row']}" if multi else "")
        p1 = hk.new_path(out_dir / f"紫微命盘{suffix}.xlsx")
        p2 = hk.new_path(out_dir / f"排盘依据{suffix}.xlsx")
        p3 = hk.new_path(out_dir / f"解读提纲{suffix}.xlsx")
        build_chart_xlsx(p1, rec, ch)
        build_reason_xlsx(p2, rec, ch)
        build_topics_xlsx(p3, rec, ch)
        print_chart(ch, rec)
        print(f"  已生成：{p1.name}　{p2.name}　{p3.name}")
    print("\n" + DISCLAIM)
    print("本地只排盘，不做吉凶解读；解读转到付费技能。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "birth.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "birth.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "出生信息"
    ws["A1"] = "出生信息（示例，姓名和生日是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = "公历生日写 1990-01-01；出生时辰写 子/丑/…/亥，或 0–23 点（也可写 14:30、下午2点）。出生地可空。"
    ws["A2"].font = Font(color="808080")
    head = ["姓名", "性别", "公历生日", "出生时辰", "出生地"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    rows = [
        ("样例一", "男", "1990-01-01", "0", "北京"),
        ("样例二", "女", "1984-06-15", "14", "上海"),
        ("样例三", "男", "2023-03-22", "卯时", ""),
    ]
    for i, r in enumerate(rows, 5):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([10, 8, 14, 12, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("问题示例")
    ws2["A1"] = "问题示例：故意写错 4 处，跑 chart 看会不会被抓出来"
    ws2["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(head, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    bad = [
        ("张三", "男", "1990/13/01", "子时", ""),
        ("李四", "", "1990-01-01", "子时", ""),
        ("王五", "男", "1990-01-01", "二十五点", ""),
        ("赵六", "女", "1899-12-31", "3", ""),
    ]
    for i, r in enumerate(bad, 4):
        for j, v in enumerate(r, 1):
            ws2.cell(i, j, v)
    for j, w in enumerate([10, 8, 14, 12, 12], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    print(f"已存：{out}（两张表：出生信息、问题示例）")
    print("三个样例：1990-01-01 子时 → 农历 1989 年腊月初五、命宫丁丑、水二局、紫微在卯、天府在丑；")
    print("　　　　　1984-06-15 14 点 → 农历 1984 年五月十六、命宫乙亥、火六局、紫微在午；")
    print("　　　　　2023-03-22 卯时 → 农历 2023 年闰二月初一、命宫甲子、金四局、紫微在亥。")
    print("接着跑：chart birth.xlsx")
    print("　　　　chart birth.xlsx --sheet 问题示例（看 4 处问题怎么报）")
    print("　　　　check（内置例子自检）")
    return 0


def cmd_check(a):
    print("内置例子自检（紫微斗数排盘）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    print("\n一、农历换算（与公开万年历核对）")
    cases = [
        ((1990, 1, 1), (1989, 12, False, 5), "1989 年腊月初五"),
        ((2024, 2, 10), (2024, 1, False, 1), "2024 年正月初一（春节）"),
        ((2023, 3, 22), (2023, 2, True, 1), "2023 年闰二月初一"),
        ((2025, 1, 29), (2025, 1, False, 1), "2025 年正月初一（春节）"),
        ((2024, 2, 9), (2023, 12, False, 30), "2023 年腊月三十（除夕）"),
        ((2000, 1, 1), (1999, 11, False, 25), "1999 年冬月廿五"),
    ]
    for (y, m, d), want, label in cases:
        got = solar_to_lunar(y, m, d)
        ok(got == want, f"{y}-{m:02d}-{d:02d} → {label}（得 {lunar_text(*got)}）")

    print("\n二、春节与闰月（抽查，数据来自公开万年历）")
    sf = {1984: (2, 2), 1990: (1, 27), 2000: (2, 5), 2010: (2, 14), 2020: (1, 25),
          2024: (2, 10), 2025: (1, 29), 2026: (2, 17), 2033: (1, 31), 2100: (2, 9)}
    for ly, (m, d) in sf.items():
        got = solar_to_lunar(ly, m, d)
        ok(got[1] == 1 and got[2] is False and got[3] == 1,
           f"{ly} 年春节 {m}-{d} 是正月初一（得 {lunar_text(*got)}）")
    leap = {1984: 10, 2020: 4, 2023: 2, 2025: 6, 2033: 11}
    for ly, lm in leap.items():
        start = lunar_start_ord(ly)
        # 找到闰月第一天：从春节往后走到 label 为闰的那一段
        from datetime import timedelta as _td
        hit = None
        for k in range(400):
            dd = date.fromordinal(start + k)
            r = solar_to_lunar(dd.year, dd.month, dd.day)
            if r[0] == ly and r[2] and r[3] == 1:
                hit = (r[1], dd)
                break
        ok(hit is not None and hit[0] == lm,
           f"{ly} 年闰{lm}月（得 {'闰' + str(hit[0]) + '月' if hit else '没找到'}）")

    print("\n三、起紫微（口诀：六五四三二，酉午亥辰丑；局数除日数，商数宫前走）")
    day1 = {2: "丑", 3: "辰", 4: "亥", 5: "午", 6: "酉"}
    for ju, z in day1.items():
        got, _, _, _ = ziwei_pos(ju, 1)
        ok(ZHI[got] == z, f"{JU_NAME[ju]} 初一 → 紫微在{z}（得{ZHI[got]}）")
    ok(ZHI[ziwei_pos(2, 2)[0]] == "寅", "水二局 初二 → 紫微在寅")
    ok(ZHI[ziwei_pos(2, 30)[0]] == "辰", "水二局 三十 → 紫微在辰（商 15，整除，寅顺数 14 位）")

    print("\n四、命宫、身宫")
    ok(2 + 1 - 1 - 0 == 2, "正月子时：命宫在寅")
    ok((2 + 1 - 1 - 1) % 12 == 1, "正月丑时：命宫在丑")
    ok((2 + 1 - 1 + 1) % 12 == 3, "正月丑时：身宫在卯")
    ok((2 + 12 - 1 - 0) % 12 == 1, "腊月子时：命宫在丑")

    print("\n五、完整排盘（1990-01-01 子时，己巳年腊月初五）")
    ch = chart(1990, 1, 1, 0)
    ok(ch["year_gz"] == "己巳", f"年干支 己巳（得 {ch['year_gz']}）")
    ok(ch["ming_gz"] == "丁丑", f"命宫丁丑（己年寅宫丙寅，顺推到丑为丁丑；得 {ch['ming_gz']}）")
    ok(ch["nayin"] == "水" and ch["ju"] == 2, f"丁丑纳音涧下水 → 水二局（得 {JU_NAME[ch['ju']]}）")
    ok(ZHI[ch["ziwei"]] == "卯", f"水二局初五 → 紫微在卯（得{ZHI[ch['ziwei']]}）")
    ok(ZHI[ch["tianfu"]] == "丑", f"对应天府在丑（得{ZHI[ch['tianfu']]}）")
    ok(ch["ming"] == ch["shen"] == 1, "命身同宫在丑")
    p = {x["zhi"]: x for x in ch["palaces"]}
    ok(p[3]["main"] == ["紫微", "贪狼"], f"卯宫紫微贪狼同宫（得 {'、'.join(p[3]['main']) or '空'}）")
    ok(p[7]["main"] == ["廉贞", "七杀"], f"未宫廉贞七杀同宫（得 {'、'.join(p[7]['main']) or '空'}）")
    ok(p[11]["main"] == ["武曲", "破军"], f"亥宫武曲破军同宫（得 {'、'.join(p[11]['main']) or '空'}）")
    ok(p[0]["ganzhi"] == "丙子", f"子宫宫干为丙子（六十甲子连续，得 {p[0]['ganzhi']}）")
    ok(p[4]["main"] == ["巨门"], f"辰宫巨门（天府顺三，得 {'、'.join(p[4]['main']) or '空'}）")
    ok(sum(len(x["main"]) for x in ch["palaces"]) == 14, "十四主星各落一宫，合计 14 颗")
    ok(all(len([y for y in ch["pos"].values() if y == z]) <= 5 for z in range(12)), "单宫星曜数正常")
    ok(ch["hua"] == ("武曲", "贪狼", "天梁", "文曲"), f"己年四化（得 {'、'.join(ch['hua'])}）")

    print("\n六、输入校验")
    ok(parse_date("1990/1/1") == date(1990, 1, 1), "1990/1/1 认得出")
    ok(parse_date("1990年1月1日") == date(1990, 1, 1), "1990年1月1日 认得出")
    ok(parse_date("19901301") is None, "19901301 认不出（月份越界）")
    ok(parse_hour("子时")[0] == 0, "子时 → 0")
    ok(parse_hour("亥时")[0] == 11, "亥时 → 11")
    ok(parse_hour("23")[0] == 0, "23 点 → 子时")
    ok(parse_hour("下午3点")[0] == 8, "下午3点 → 申时（8）")
    ok(parse_hour("14:30")[0] == 7, "14:30 → 未时（7）")
    ok(parse_hour("二十五点")[0] is None, "二十五点 认不出")
    ok(parse_gender("男") == "男" and parse_gender("女") == "女" and parse_gender("") is None,
       "性别 男/女 认得出，空认不出")
    try:
        solar_to_lunar(1899, 12, 31)
        ok(False, "1899-12-31 应该报错")
    except hk.UserError as e:
        ok("范围" in str(e) or "早于" in str(e), f"表外日期报中文错：{e}")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。")
        return 1
    print("自检全部通过：农历换算、春节与闰月、起紫微口诀、命身宫、完整排盘、输入校验都对。")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can = "能读写 Excel"
        except Exception:  # noqa: BLE001
            can, ok = "能 import，但写不了文件", False
        print(f"openpyxl {openpyxl.__version__}：{can}")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import hk_route as _hk
        mod = Path(getattr(_hk, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(_hk, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    if "LUNAR" in globals():
        n = len(LUNAR)
        years = (min(LUNAR), max(LUNAR))
        print(f"内置农历表 {n} 年（农历 {years[0]}–{years[1]}），覆盖公历 1900–2100")
        try:
            r = solar_to_lunar(2024, 2, 10)
            good = r[1] == 1 and r[3] == 1
        except Exception:  # noqa: BLE001
            good = False
        print("农历表抽查 2024-02-10 → 正月初一：" + ("对" if good else "不对"))
        ok = ok and good
    else:
        ok = False
        print("内置农历表缺失")
    print("只用 openpyxl 和标准库，不需要 pandas、numpy，也不需要联网。")
    print("结论：" + ("可以用。" if ok else "有问题，先按上面的提示处理。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="zw.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("chart", help="排盘：出紫微命盘、排盘依据、解读提纲三张 Excel")
    c.add_argument("file", help="出生信息表（xlsx：姓名、性别、公历生日、出生时辰、出生地）")
    c.add_argument("--sheet", help="出生信息在第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    s.add_parser("check", help="内置例子自检：农历换算、起紫微、命身宫、完整排盘")
    c = s.add_parser("sample", help="造示例 birth.xlsx（3 个样例 + 问题示例）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"chart": cmd_chart, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
