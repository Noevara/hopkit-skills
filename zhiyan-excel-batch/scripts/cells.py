"""单元格取值的识别与转换：空值、全角、数字、日期、长数字（学号 / 身份证号 / 手机号）。"""
from __future__ import annotations

import datetime as dt
import re


class UserError(Exception):
    """给用户看的错误：说清哪里不对、怎么办。"""


# ---------------------------------------------------------------- 空值与文本

def is_blank(v) -> bool:
    return v is None or (isinstance(v, str) and v.strip() == "")


FW_ALNUM = {**{0xFF10 + i: 0x30 + i for i in range(10)},
            **{0xFF21 + i: 0x41 + i for i in range(26)},
            **{0xFF41 + i: 0x61 + i for i in range(26)},
            0x3000: 0x20}
# 只在「整格都是数字、日期、电话一类」时才转的全角符号（避免把中文里的全角标点改掉）
FW_PUNCT = {0xFF0E: ord("."), 0xFF0D: ord("-"), 0xFF0B: ord("+"), 0xFF0F: ord("/"), 0xFF1A: ord(":"),
            0xFF05: ord("%"), 0xFF0C: ord(",")}
_FW_RE = re.compile("[０-９Ａ-Ｚａ-ｚ　]")
_NUMLIKE_RE = re.compile(r"^[\s　0-9０-９.\-+/:%,．－＋／：％，]+$")


def has_fullwidth(s: str) -> bool:
    return bool(_FW_RE.search(s))


def to_halfwidth(s: str) -> str:
    t = s.translate(FW_ALNUM)
    if _NUMLIKE_RE.match(s):
        t = t.translate(FW_PUNCT)
    return t


def display(v) -> str:
    """单元格在 Excel 里大致显示成什么（用于报告和逐字核对的「原文」）。"""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, int):
        return str(v)
    if isinstance(v, float):
        if v.is_integer() and abs(v) < 1e15:
            return str(int(v))
        if v.is_integer():
            return f"{v:.0f}"
        return repr(v)
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%d") if (v.hour, v.minute, v.second) == (0, 0, 0) else v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, dt.date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, dt.time):
        return v.strftime("%H:%M:%S")
    return str(v)


def short(v, n=30, mark=True) -> str:
    """mark：首尾有空格时加「」，让空格看得见；调用方自己已经加了「」时传 False。"""
    s = display(v).replace("\n", "↵").replace("|", "／")
    if mark and isinstance(v, str) and v != v.strip():
        s = f"「{s}」"
    return s if len(s) <= n else s[:n] + "…"


# ---------------------------------------------------------------- 数字

_NUM_RE = re.compile(r"^[-+]?(\d+(\.\d*)?|\.\d+)$")
_THOUSANDS_RE = re.compile(r"^[-+]?\d{1,3}(,\d{3})+(\.\d+)?$")
SCI_RE = re.compile(r"^\s*[-+]?\d(\.\d+)?[eE]\+?\d+\s*$")


def text_number(s: str, halfwidth=True):
    """文本能否读成数字：返回 int / float，读不了返回 None。带前导 0 的整数（如 007）不算数字。"""
    t = to_halfwidth(s) if halfwidth else s
    t = t.strip()
    if _THOUSANDS_RE.match(t):
        t = t.replace(",", "")
    if not _NUM_RE.match(t):
        return None
    body = t.lstrip("+-")
    if len(body) > 1 and body[0] == "0" and body[1] != ".":
        return None
    if "." in t:
        return float(t)
    return int(t)


def as_number(v):
    """数字单元格或能读成数字的文本 → 数字；否则 None。"""
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return v
    if isinstance(v, str):
        return text_number(v)
    return None


# ---------------------------------------------------------------- 日期

DATE_HINTS = ("日期", "时间", "生日", "出生", "年月日")
EXCEL_EPOCH = dt.date(1899, 12, 30)
_DATE_PATS = [
    (re.compile(r"^(\d{4})-(\d{1,2})-(\d{1,2})$"), "2026-09-01（横线）"),
    (re.compile(r"^(\d{4})/(\d{1,2})/(\d{1,2})$"), "2026/9/1（斜线）"),
    (re.compile(r"^(\d{4})\.(\d{1,2})\.(\d{1,2})$"), "2026.09.01（点）"),
    (re.compile(r"^(\d{4})年(\d{1,2})月(\d{1,2})日?$"), "2026年9月1日"),
    (re.compile(r"^(\d{4})(\d{2})(\d{2})$"), "20260901（8 位数字）"),
]
_TIME_TAIL = re.compile(r"^(.*?\d)[\sT]+(\d{1,2}):(\d{2})(?::(\d{2}))?$")


def date_style(v, hinted: bool):
    """返回 (写法, 日期值)；不是日期返回 (None, None)。hinted：列名像日期列时才把纯数字当序列号。"""
    if isinstance(v, dt.datetime):
        d = v.date() if (v.hour, v.minute, v.second) == (0, 0, 0) else v.replace(microsecond=0)
        return "Excel 日期格式", d
    if isinstance(v, dt.date):
        return "Excel 日期格式", v
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        if hinted and 20000 <= v <= 80000:
            d = EXCEL_EPOCH + dt.timedelta(days=int(v))
            frac = v - int(v)
            if frac:
                return "Excel 序列号（数字）", dt.datetime.combine(d, dt.time()) + dt.timedelta(seconds=round(frac * 86400))
            return "Excel 序列号（数字）", d
        if hinted and isinstance(v, int) and 19000101 <= v <= 21001231:
            v = str(v)
        else:
            return None, None
    if not isinstance(v, str):
        return None, None
    t = to_halfwidth(v).strip()
    tm = None
    m = _TIME_TAIL.match(t)
    if m:
        t, tm = m.group(1), (int(m.group(2)), int(m.group(3)), int(m.group(4) or 0))
    for pat, label in _DATE_PATS:
        m = pat.match(t)
        if not m:
            continue
        if label.startswith("2026090") and not hinted:
            return None, None
        try:
            d = dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None, None
        if tm:
            try:
                return label, dt.datetime.combine(d, dt.time(*tm))
            except ValueError:
                return None, None
        return label, d
    if hinted and SCI_RE.match(t) is None:
        n = text_number(t)
        if n is not None and 20000 <= n <= 80000:
            return "Excel 序列号（数字）", EXCEL_EPOCH + dt.timedelta(days=int(n))
    return None, None


def date_hinted(col: str) -> bool:
    return any(h in col for h in DATE_HINTS)


# ---------------------------------------------------------------- 长数字（标识列）

ID_HINTS = ("学号", "工号", "身份证", "证件号", "手机", "电话", "联系方式", "编号", "准考证", "卡号", "账号",
            "帐号", "邮编", "QQ", "qq", "学籍号", "考生号", "银行卡", "代码")
ID_EXCLUDE = ("序号",)


def id_hinted(col: str) -> bool:
    return any(h in col for h in ID_HINTS) and not any(x in col for x in ID_EXCLUDE)


def id_text(v):
    """标识列的值 → 文本（数字单元格按整数原样写成文字）。"""
    if v is None:
        return None
    if isinstance(v, bool):
        return display(v)
    if isinstance(v, int):
        return str(v)
    if isinstance(v, float):
        return display(v)
    if isinstance(v, (dt.date, dt.datetime)):
        return display(v)
    return str(v)


def digits_len(v):
    """长数字的位数（数字单元格或全是数字的文本），不是返回 None。"""
    if isinstance(v, bool):
        return None
    if isinstance(v, int):
        return len(str(abs(v)))
    if isinstance(v, float) and v.is_integer():
        return len(f"{abs(v):.0f}")
    if isinstance(v, str):
        t = to_halfwidth(v).strip()
        if t.isdigit():
            return len(t)
    return None


def lost_precision(v) -> bool:
    """数字单元格超过 15 位有效数字（Excel 已把后几位变成 0），或文本是科学计数法。"""
    if isinstance(v, bool):
        return False
    if isinstance(v, (int, float)):
        return abs(v) >= 1e15
    if isinstance(v, str):
        return bool(SCI_RE.match(v))
    return False


def norm_key(v, pad: int | None = None):
    """判重、匹配用的键：去首尾空格、全角转半角、数字写成文字；空值返回 None。"""
    if is_blank(v):
        return None
    t = to_halfwidth(id_text(v)).strip() if not isinstance(v, str) else to_halfwidth(v).strip()
    if pad and t.isdigit() and len(t) < pad:
        t = t.zfill(pad)
    return t
