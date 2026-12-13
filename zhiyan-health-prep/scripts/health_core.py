"""看病前准备的计算：认化验单上的指标行、按每份报告自己的参考范围比较、时间线、吃药时间表。不联网。

  Lib()                         化验项目库（assets/indicators.json）：名称、别名、单位、组、通俗说明、挂科参考
  parse_page(文字, lib, mk)     一页化验单 / 检查报告 → Page（指标行、报告日期、检查结论原文、危急值、没认出的行数）
  state(记录)                   按这份报告自己的参考范围：高于 / 低于 / 在范围内 / 报告上没写参考范围
  compare(上次, 这次)           和上次比；单位不同、参考范围不同的不比
  parse_times / slot_time        吃药时间：早、中、晚、睡前或 08:00
"""
from __future__ import annotations

import datetime as _dt
import json
import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

HERE = Path(__file__).resolve().parent


class UserError(Exception):
    pass


def asset(name: str):
    return json.loads((HERE.parent / "assets" / name).read_text(encoding="utf-8"))

# ---------------------------------------------------------------- 项目库


def nkey(s: str) -> str:
    """比对项目名用：全角转半角、去空格和连字符、不分大小写。"""
    s = unicodedata.normalize("NFKC", str(s or "")).replace("µ", "μ")
    return re.sub(r"[\s\-_·•*]+", "", s).casefold()


class Lib:
    def __init__(self, data: dict | None = None):
        d = data or asset("indicators.json")
        self.items: list[dict] = d["items"]
        self.ask_first: str = d["ask_first"]
        self.depts: dict = d["depts"]
        self.dept_note: dict = d.get("dept_note", {})
        self.by_name = {i["name"]: i for i in self.items}
        self.alias: dict[str, list[dict]] = {}
        for i in self.items:
            for a in [i["name"]] + i["aliases"]:
                lst = self.alias.setdefault(nkey(a), [])
                if i not in lst:
                    lst.append(i)
        self.maxlen = max(len(k) for k in self.alias)

    def lookup(self, name: str) -> list[dict]:
        """「白细胞计数(WBC)」「WBC」「白细胞计数」都认；认不出返回 []。"""
        k = nkey(name)
        if k in self.alias:
            return self.alias[k]
        m = re.fullmatch(r"(.+?)\((.+)\)", k)
        if m:
            for part in (m[1], m[2]):
                if part in self.alias:
                    return self.alias[part]
        return []

    def item(self, name: str) -> dict | None:
        return self.by_name.get(name)

# ---------------------------------------------------------------- 一行里的各个部分

_UNIT_FIX = [(re.compile(r"[x×*]?\s*10\s*(?:\^|\*|e|E)?\s*([0-9]{1,2}|[⁹¹²]{1,2})\s*/\s*[lL]"),
              lambda m: f"10^{unicodedata.normalize('NFKC', m[1])}/L"),
             (re.compile(r"[uµ]mol/[lL]"), lambda m: "μmol/L"), (re.compile(r"mmol/l"), lambda m: "mmol/L"),
             (re.compile(r"[uµ]IU/m[lL]"), lambda m: "μIU/mL"), (re.compile(r"[uµ]g/[lL]"), lambda m: "μg/L"),
             (re.compile(r"/[uµ]L"), lambda m: "/μL"), (re.compile(r"(?<=[gU])/l\b"), lambda m: "/L"),
             (re.compile(r"(?<=g|U|L)/ml\b"), lambda m: "/mL")]
_UNIT_WORDS = {"fl": "fL", "pg": "pg", "%": "%", "mm/h": "mm/h", "/hp": "/HP", "个/hp": "/HP", "u/l": "U/L", "iu/l": "IU/L"}
_QUAL = re.compile(r"^(?:阴性|阳性|弱阳性|可疑|微量|正常|neg(?:ative)?|pos(?:itive)?|normal|trace|"
                   r"[-+]|[+]{2,4}|±|\+-|[1-4]\+|阴性\(-\)|阳性\(\+{1,4}\)|\(-\)|\(\+{1,4}\)|未检出|检出)$", re.I)
_NUM = re.compile(r"^([<>≤≥]?)(\d+(?:\.\d+)?)$")
_ARROW = {"↑": "↑", "↓": "↓", "h": "↑", "l": "↓", "高": "↑", "低": "↓", "偏高": "↑", "偏低": "↓", "↑↑": "↑", "↓↓": "↓", "▲": "↑", "▼": "↓"}
_RANGE = re.compile(r"^(\d+(?:\.\d+)?)-(\d+(?:\.\d+)?)$|^([<>≤≥])(\d+(?:\.\d+)?)$")
_DATE = re.compile(r"(20\d\d)\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})")
_TIME = re.compile(r"^\d{1,2}:\d{2}(?::\d{2})?$")
# 这些字开头的不是指标：个人信息、表头、落款
PII_LABEL = re.compile(r"姓名|性别|年龄|出生|病历|门诊|住院|床|科室|病区|医生|医师|送检|样本|标本|条码|编号|日期|时间|电话|手机|地址|"
                       r"医院|卡号|身份证|ID|检验者|检验员|审核|报告|备注|诊断|临床|单位|项目|结果|参考|提示|序号|代号|页|签名|签字|核对|"
                       r"申请|接收|采集|采样|仪器|方法", re.I)


def fix_unit(s: str) -> str:
    s = unicodedata.normalize("NFKC", s).replace("µ", "μ")
    for rx, fn in _UNIT_FIX:
        s = rx.sub(fn, s)
    return _UNIT_WORDS.get(s.casefold(), s)


def is_unit(s: str) -> bool:
    s = fix_unit(s)
    if s.casefold() in {v.casefold() for v in _UNIT_WORDS.values()}:
        return True
    return bool(re.fullmatch(r"(?:10\^\d{1,2}|[a-zA-Zμ]{1,6}\d?)?/(?:[a-zA-Zμ]{1,5}|HP|min/1\.73m2)(?:/1\.73m2)?|%|‰|mm/h|"
                             r"m?[mnpμ]?(?:mol|g|IU|U|ml)/[a-zA-Z]{1,3}|mL/min/1\.73m2|L/L|ng/mL|pg/mL", s))


def qual_key(s: str) -> str:
    s = re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(s or ""))).casefold()
    if s in ("阴性", "-", "neg", "negative", "阴性(-)", "(-)", "未检出", "normal", "正常"):
        return "阴性"
    if s in ("±", "+-", "弱阳性", "可疑", "微量", "trace"):
        return "弱阳性"
    if s.startswith("阳性") or s in ("pos", "positive", "检出") or re.fullmatch(r"\(?\+{1,4}\)?|[1-4]\+", s):
        return "阳性"
    return s


def parse_ref(s: str) -> tuple[float | None, float | None]:
    m = _RANGE.match(s or "")
    if not m:
        return None, None
    if m[1]:
        return float(m[1]), float(m[2])
    v = float(m[4])
    return (None, v) if m[3] in "<≤" else (v, None)


def _pre(line: str) -> str:
    """「3.9 - 6.1」→「3.9-6.1」、「< 5.2」→「<5.2」、「6.4↑」→「6.4 ↑」，方便按空白拆。"""
    s = unicodedata.normalize("NFKC", line).replace("µ", "μ")
    s = re.sub(r"(\d)\s*(?:-{1,2}|~|～|—|–|至)\s*(\d)", r"\1-\2", s)
    s = re.sub(r"([<>≤≥])\s+(\d)", r"\1\2", s)
    s = re.sub(r"(\d)\s*([↑↓▲▼]+)", r"\1 \2", s)
    s = re.sub(r"(\d)([HL])(?![a-zA-Z])", r"\1 \2", s)
    s = re.sub(r"(?<=\d)\s*\*(?=\s|$)", "", s)
    s = re.sub(r"×\s*10", "×10", s)
    s = re.sub(r"(10)\s*\^\s*(\d)", r"\1^\2", s)
    return s


@dataclass
class Row:
    name: str                     # 报告上的写法
    cands: list                   # 项目库里对得上的（可能几个，比如尿里的「白细胞」和血里的）
    value: str = ""
    unit: str = ""
    ref: str = ""
    flag: str = ""
    critical: bool = False
    item: dict | None = None

    @property
    def num(self) -> float | None:
        m = _NUM.match(self.value)
        return float(m[2]) if m else None


@dataclass
class Page:
    rows: list[Row] = field(default_factory=list)
    date: _dt.date | None = None
    conclusions: list[tuple[str, str]] = field(default_factory=list)   # [(标题, 原文)]
    critical: bool = False        # 报告上标了危急值
    skipped: int = 0              # 没认出的行
    exam: str = ""                # 检查报告的类型（超声、CT……）


def _tokens(line: str) -> list[str]:
    return [t for t in re.split(r"[\s\t]+", _pre(line).replace("：", ":")) if t]


def _name_at(toks: list[str], i: int, lib: Lib) -> tuple[int, list[dict], str]:
    """从第 i 个词开始最多拼 3 个词，最长的能对上项目库的算项目名。返回（用了几个词，候选，原文）。"""
    for n in (3, 2, 1):
        if i + n > len(toks):
            continue
        raw = " ".join(toks[i:i + n])
        if nkey(raw) in lib.alias:            # 「CA 125」「胱抑素 C」
            return n, lib.alias[nkey(raw)], raw
        if n > 1 and any(_NUM.match(t) or _RANGE.match(t) or is_unit(t) for t in toks[i:i + n]):
            continue
        c = lib.lookup(raw)
        if c:
            return n, c, raw
    return 0, [], ""


def _namelike(t: str) -> bool:
    if _NUM.match(t) or _RANGE.match(t) or _QUAL.match(t) or nkey(t) in _ARROW or is_unit(t) or _DATE.search(t) or _TIME.match(t):
        return False
    if PII_LABEL.search(t) or ":" in t:
        return False
    return bool(re.search(r"[一-鿿]", t)) and len(t) <= 14 or bool(re.fullmatch(r"[A-Za-z][A-Za-z0-9\-]{1,9}(?:\([A-Za-z0-9]+\))?", t))


def parse_line(line: str, lib: Lib) -> list[Row]:
    toks = _tokens(line)
    rows: list[Row] = []
    cur: Row | None = None
    i = 0
    while i < len(toks):
        t = toks[i]
        n, cands, raw = _name_at(toks, i, lib)
        if not n and _namelike(t) and (cur is None or cur.value):
            # 库里没有的项目：后面紧跟着结果，再跟单位或参考范围的才算
            nxt = toks[i + 1:i + 5]
            if nxt and (_NUM.match(nxt[0]) or _QUAL.match(nxt[0])) and any(is_unit(x) or _RANGE.match(x) for x in nxt[1:]):
                n, cands, raw = 1, [], t
        if n:
            cur = Row(raw, cands)
            rows.append(cur)
            i += n
            continue
        i += 1
        if cur is None:
            continue
        k = nkey(t)
        if not cur.value and (_NUM.match(t) or _QUAL.match(t)):
            cur.value = t
        elif cur.value and not cur.flag and k in _ARROW:
            cur.flag = _ARROW[k]
        elif cur.value and not cur.unit and is_unit(t):
            cur.unit = fix_unit(t)
        elif cur.value and not cur.ref and (_RANGE.match(t) or (_QUAL.match(t) and not _NUM.match(t))):
            cur.ref = t
        elif "危急" in t:
            cur.critical = True
    return [r for r in rows if r.value]


def _resolve(rows: list[Row], groups: dict[str, int]) -> None:
    """同名的（尿里的「白细胞」「葡萄糖」和血里的）按结果是不是阴性阳性、单位、同一页别的项目所在的组来定。"""
    for r in rows:
        if len(r.cands) <= 1:
            r.item = r.cands[0] if r.cands else None
            continue
        qual = not _NUM.match(r.value) or "/hp" in r.unit.casefold() or "/μl" in r.unit.casefold()

        def score(it):
            s = 0
            if r.unit and fix_unit(r.unit) in it["units"]:
                s += 3
            if bool(it.get("qual")) == qual:
                s += 2
            return s + groups.get(it["group"], 0) / 100
        r.item = max(r.cands, key=score)


_DATE_LABEL = [re.compile(p) for p in (r"(?:采样|采集|取样|抽血)(?:日期|时间)", r"(?:检验|检查|检测)(?:日期|时间)",
                                       r"(?:报告|审核)(?:日期|时间)", r"(?:送检|接收)(?:日期|时间)")]
_CONC_HEAD = re.compile(r"^\s*(检查结论|超声提示|超声诊断|影像诊断|诊断意见|检查提示|印象|结论|意见)\s*[:：]?\s*(.*)$")
_CONC_STOP = re.compile(r"^\s*(?:报告医生|报告医师|审核|检查医生|检查医师|诊断医生|记录员|录入|报告日期|报告时间|检查日期|签名|签字|"
                        r"注[:：]|本报告|此报告|仅供临床参考|医师[:：]|医生[:：]|检查所见|超声所见|影像所见|打印)")
_EXAM = [(r"超声|彩超|B超|B 超", "超声检查"), (r"CT", "CT 检查"), (r"MRI|核磁", "核磁共振检查"), (r"X线|DR|胸片|X光", "X 线检查"),
         (r"心电图", "心电图"), (r"胃镜", "胃镜检查"), (r"肠镜", "肠镜检查"), (r"钼靶", "乳腺钼靶"), (r"骨密度", "骨密度检查")]
_PART = re.compile(r"(?:检查部位|检查项目|部位)\s*[:：]\s*([^\s:：]{1,30})")
# 病历号、门诊号这类：值整个换成代号
MED_ID = re.compile(r"(病历号|门诊号|住院号|就诊号|登记号|检查号|申请单号|标本号|样本号|条码号?|床号|医保卡号|卡号|ID号?|编号)\s*[:：]?\s*([A-Za-z0-9\-]{2,24})")
HOSPITAL = re.compile(r"[一-鿿]{2,20}?(?:人民医院|中医院|医院|卫生院|社区卫生服务中心|卫生服务中心|体检中心|门诊部|诊所|妇幼保健院)")


def mask_med(mk, s: str) -> str:
    s = MED_ID.sub(lambda m: f"{m[1]}{mk.code('编号', m[2])}", s)
    s = HOSPITAL.sub(lambda m: mk.code("医院", m[0]), s)
    return mk.text(s)


def _date(s: str) -> _dt.date | None:
    m = _DATE.search(s)
    if not m:
        return None
    try:
        return _dt.date(int(m[1]), int(m[2]), int(m[3]))
    except ValueError:
        return None


def parse_page(text: str, lib: Lib, mk) -> Page:
    pg = Page()
    lines = [ln for ln in (text or "").replace("\r", "").split("\n") if ln.strip()]
    # 报告日期：采样 > 检验 > 报告 > 送检；都没有的用第一个不是出生日期的日期
    for rx in _DATE_LABEL:
        for ln in lines:
            m = rx.search(ln)
            if m and (d := _date(ln[m.end():])):
                pg.date = d
                break
        if pg.date:
            break
    if not pg.date:
        for ln in lines:
            if "出生" not in ln and (d := _date(ln)):
                pg.date = d
                break
    exam = " ".join(lines[:6])
    for rx, name in _EXAM:
        if re.search(rx, exam):
            pg.exam = name
            m = _PART.search("\n".join(lines))
            if m:
                pg.exam += "（" + mask_med(mk, m[1].strip()) + "）"
            break
    conc: list[str] | None = None
    head = ""
    for ln in lines:
        if conc is not None:
            if _CONC_STOP.match(ln) or _CONC_HEAD.match(ln) or len(conc) >= 20:
                pg.conclusions.append((head, "\n".join(conc)))
                conc = None
            else:
                conc.append(mask_med(mk, ln.replace("\t", " ").strip()))
                continue
        m = _CONC_HEAD.match(ln)
        if m and (pg.exam or m[1] != "意见"):
            head = m[1]
            conc = [mask_med(mk, m[2].replace("\t", " ").strip())] if m[2].strip() else []
            continue
        rows = parse_line(ln, lib)
        legend = ("偏高" in ln and "偏低" in ln) or ("↑" in ln and "↓" in ln and not rows)
        if "危急" in ln and not legend:
            if rows:
                for r in rows:
                    r.critical = True
            elif not re.search(r"参考|结果|单位", ln):
                pg.critical = True
        if rows:
            pg.rows += rows
        elif not legend:
            pg.skipped += 1
    if conc is not None:
        pg.conclusions.append((head, "\n".join(conc)))
    pg.conclusions = [(h, t) for h, t in pg.conclusions if t.strip()]
    groups: dict[str, int] = {}
    for r in pg.rows:
        if len(r.cands) == 1:
            groups[r.cands[0]["group"]] = groups.get(r.cands[0]["group"], 0) + 1
    _resolve(pg.rows, groups)
    if any(r.critical for r in pg.rows):
        pg.critical = True
    return pg

# ---------------------------------------------------------------- 比较（只按报告自己的参考范围）

HIGH, LOW, IN, NOREF = "高于报告的参考范围", "低于报告的参考范围", "在报告的参考范围内", "报告上没写参考范围"
QDIFF, QSAME, LOOK = "和报告的参考结果不同", "和报告的参考结果一样", "请看报告原文"


def state(r: dict) -> str:
    v, ref, flag = str(r.get("value") or ""), str(r.get("ref") or ""), r.get("flag") or ""
    m = _NUM.match(v)
    if not m:
        if not ref:
            return f"报告标了 {flag}" if flag else NOREF
        if _QUAL.match(v) and _QUAL.match(ref):
            return QSAME if qual_key(v) == qual_key(ref) else QDIFF
        return f"报告标了 {flag}" if flag else LOOK
    lo, hi = parse_ref(ref)
    if lo is None and hi is None:
        return f"报告标了 {flag}" if flag else (NOREF if not ref else LOOK)
    x = float(m[2])
    if m[1]:      # 「<0.5」这类：只有确定在范围里的才说在范围内
        if flag:
            return HIGH if flag == "↑" else LOW
        if m[1] in "<≤" and hi is not None and x <= hi and not lo:
            return IN
        if m[1] in ">≥" and lo is not None and x >= lo and hi is None:
            return IN
        return LOOK
    if hi is not None and x > hi:
        return HIGH
    if lo is not None and x < lo:
        return LOW
    return IN


def out_of_range(st: str) -> bool:
    return st in (HIGH, LOW, QDIFF) or st.startswith("报告标了")


def _dec(v: str) -> int:
    m = re.search(r"\.(\d+)", v)
    return len(m[1]) if m else 0


def compare(prev: dict | None, cur: dict) -> str:
    if not prev:
        return "第一次"
    if (prev.get("unit") or "") != (cur.get("unit") or ""):
        return f"单位不同（上次是 {prev.get('unit') or '没写单位'}），不直接比"
    a, b = _NUM.match(str(prev.get("value"))), _NUM.match(str(cur.get("value")))
    if not (a and b) or a[1] or b[1]:
        return "上次是「" + str(prev.get("value")) + "」"
    if (prev.get("ref") or "") != (cur.get("ref") or ""):
        return "两次报告的参考范围不同，不直接比"
    d = float(b[2]) - float(a[2])
    k = max(_dec(a[2]), _dec(b[2]))
    if abs(d) < 10 ** -(k + 1):
        return "和上次一样"
    return f"比上次{'高' if d > 0 else '低'} {abs(d):.{k}f}"


def streak(states: list[str]) -> str:
    """从最近一次往前数，连续几次高于（或低于）报告的参考范围。"""
    if not states or states[-1] not in (HIGH, LOW):
        return ""
    n = 0
    for s in reversed(states):
        if s != states[-1]:
            break
        n += 1
    return f"连续 {n} 次{states[-1]}" if n >= 2 else ""

# ---------------------------------------------------------------- 吃药时间

SLOTS = {"早": "08:00", "早上": "08:00", "早晨": "08:00", "早饭": "08:00", "早餐": "08:00", "上午": "08:00",
         "中": "12:00", "中午": "12:00", "午": "12:00", "午饭": "12:00", "午餐": "12:00",
         "晚": "18:00", "晚上": "18:00", "晚饭": "18:00", "晚餐": "18:00", "下午": "15:00",
         "睡前": "21:30", "临睡": "21:30"}
SLOT_NAME = {"08:00": "早", "12:00": "中", "15:00": "下午", "18:00": "晚", "21:30": "睡前"}
MEALS = ("饭前", "饭后", "随餐", "空腹", "不限")
_COUNT = {"1": ["早"], "一": ["早"], "2": ["早", "晚"], "两": ["早", "晚"], "二": ["早", "晚"],
          "3": ["早", "中", "晚"], "三": ["早", "中", "晚"], "4": ["早", "中", "晚", "睡前"], "四": ["早", "中", "晚", "睡前"]}


def parse_times(s: str | None) -> list[str]:
    """「早,晚」「一天2次」「08:00,20:00」→ ["08:00", "18:00"]；看不懂报错。"""
    s = unicodedata.normalize("NFKC", str(s or "")).strip()
    if not s:
        return []
    m = re.fullmatch(r"(?:一天|每天|每日|日)?\s*([1-4一二两三四])\s*次", s) or re.fullmatch(r"([1-4])", s)
    parts = _COUNT[m[1]] if m else [x for x in re.split(r"[,，、/ ]+", s) if x]
    out = []
    for p in parts:
        if re.fullmatch(r"\d{1,2}:\d{2}", p):
            h, mi = map(int, p.split(":"))
            if h > 23 or mi > 59:
                raise UserError(f"时间「{p}」不对")
            t = f"{h:02d}:{mi:02d}"
        elif p in SLOTS:
            t = SLOTS[p]
        else:
            raise UserError(f"吃药时间「{p}」看不懂：写 早、中、晚、睡前，或 08:00 这样，逗号分开")
        if t not in out:
            out.append(t)
    return sorted(out)


def slot_label(t: str) -> str:
    return SLOT_NAME.get(t, t)


def drug_key(name: str) -> str:
    return re.sub(r"[\s()（）]|片|胶囊|缓释|控释|肠溶|颗粒|分散|口服液|注射液|盐酸|苯磺酸|甲磺酸|马来酸|酒石酸|琥珀酸", "",
                  unicodedata.normalize("NFKC", name))


def same_drug(a: str, b: str) -> bool:
    x, y = drug_key(a), drug_key(b)
    return bool(x and y) and (x == y or (min(len(x), len(y)) >= 3 and (x in y or y in x)))
