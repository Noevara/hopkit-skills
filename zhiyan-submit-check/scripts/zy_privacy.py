"""技能共用：敏感信息扫描。只在本机读文件，原文不出本机。

终端里只打印打码后的内容（身份证 3201**********12、手机 138****5678、姓名 张*），
原文只写进给用户本人看的本地文件。只用标准库；PDF 用 pypdfium2，没有时退回 PyMuPDF / pypdf（都没有就跳过 PDF）。

  scan_paths(路径...)                  扫描，返回每个文件的 FileScan
  guard(路径..., ok=, not_classified=)  其他技能的强制前置检查，返回 True 才继续
  mask(值, 类型)                        打码
"""
from __future__ import annotations

import csv
import datetime as _dt
import io
import re
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from pathlib import Path

# ---------------------------------------------------------------- 识别规则

_B = r"(?<![0-9A-Za-z_.\-/])"
_E = r"(?![0-9A-Za-z_]|\.\d)"
_CJK = "㐀-鿿"

_PROV = {11, 12, 13, 14, 15, 21, 22, 23, 31, 32, 33, 34, 35, 36, 37, 41, 42, 43, 44, 45, 46,
         50, 51, 52, 53, 54, 61, 62, 63, 64, 65, 71, 81, 82, 91}
_ID_W = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2]


def _date_ok(y: int, m: int, d: int) -> bool:
    try:
        return _dt.date(y, m, d) <= _dt.date.today()
    except ValueError:
        return False


def id18_ok(s: str) -> bool:
    if int(s[:2]) not in _PROV or not _date_ok(int(s[6:10]), int(s[10:12]), int(s[12:14])):
        return False
    total = sum(int(c) * w for c, w in zip(s[:17], _ID_W))
    return "10X98765432"[total % 11] == s[17].upper()


def luhn_ok(d: str) -> bool:
    total = 0
    for i, c in enumerate(reversed(d)):
        n = int(c)
        if i % 2:
            n = n * 2 - 9 if n > 4 else n * 2
        total += n
    return total % 10 == 0


_RX = {
    "id18": re.compile(_B + r"([1-9]\d{5}(?:18|19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx])" + _E),
    "id15": re.compile(r"(?:身份证|证件)(?:号码?)?\s*(?:是|为)?\s*[:：]?\s*(\d{15})" + _E),
    "phone": re.compile(_B + r"((?:\+?86[- ]?)?1[3-9]\d(?:[- ]?\d{4}){2})" + _E),
    "tel": re.compile(_B + r"((?:[(（]0\d{2,3}[)）]\s*|0\d{2,3}[-－ ])\d{7,8}(?:[-转]\d{1,5})?)" + _E),
    "card": re.compile(_B + r"(\d{4}(?:[ -]\d{4}){3}(?:[ -]?\d{1,3})?|\d{16,19})" + _E),
    "email": re.compile(r"(?<![A-Za-z0-9._%+-])([A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.([A-Za-z]{2,24}))(?![A-Za-z0-9-])"),
    "stuid": re.compile(r"(?:学号|学生号|学籍号|学生证号|工号|员工号|职工号|校园卡号|一卡通号?|Student\s*(?:ID|No\.?|Number)|Employee\s*(?:ID|No\.?))"
                        r"\s*(?:是|为)?\s*[:：#]?\s*([A-Za-z]{0,4}\d{5,14})(?![0-9A-Za-z])", re.I),
    "im": re.compile(r"(?:微信号?|vx|wx|WeChat|QQ号?|Q号)\s*(?:是|为|号)?\s*[:：]?\s*([A-Za-z][A-Za-z0-9_-]{5,19}|\d{5,12})(?![0-9A-Za-z_-])", re.I),
    "passport": re.compile(r"(?:护照|passport|军官证|士兵证|港澳通行证|台胞证|驾驶证|驾照)\s*(?:号码?|No\.?|number)?\s*(?:是|为)?\s*[:：#]?\s*"
                           r"([A-Za-z]{0,2}\d{6,17}[A-Za-z0-9]?)(?![0-9A-Za-z])", re.I),
    "plate": re.compile(r"(?<![A-Za-z0-9])([京津沪渝冀豫云辽黑湘皖鲁新苏浙赣鄂桂甘晋蒙陕吉闽贵粤青藏川宁琼][A-HJ-NP-Z][·•]?"
                        r"(?=[A-HJ-NP-Z0-9]{0,5}\d)[A-HJ-NP-Z0-9]{4,5}[A-HJ-NP-Z0-9挂学警])(?![A-Za-z0-9])"),
    "unit": re.compile(r"(?<!\d)(\d{5}部队)"),
    "ip": re.compile(r"(?<![\d.])((?:(?:25[0-5]|2[0-4]\d|1\d\d|[1-9]?\d)\.){3}(?:25[0-5]|2[0-4]\d|1\d\d|[1-9]?\d))(?![\d.])"),
    "coord": re.compile(r"(?<![\d.])(-?\d{1,3}\.\d{5,})\s*[,，]\s*(-?\d{1,3}\.\d{5,})(?![\d.])"),
}

_KEYS = [re.compile(p) for p in (
    r"(?<![A-Za-z0-9])(sk-[A-Za-z0-9_-]{16,})",
    r"(?<![A-Z0-9])((?:AKIA|ASIA)[0-9A-Z]{16})(?![A-Z0-9])",
    r"(?<![A-Za-z0-9])(LTAI[0-9A-Za-z]{12,24})(?![A-Za-z0-9])",
    r"(?<![A-Za-z0-9])(gh[pousr]_[A-Za-z0-9]{30,}|github_pat_[A-Za-z0-9_]{50,})",
    r"(?<![A-Za-z0-9])(AIza[0-9A-Za-z_-]{35})",
    r"(?<![A-Za-z0-9])(xox[baprs]-[A-Za-z0-9-]{10,})",
    r"(?<![A-Za-z0-9_-])(eyJ[A-Za-z0-9_-]{8,}\.eyJ[A-Za-z0-9_-]{8,}\.[A-Za-z0-9_-]{8,})",
    r"(-----BEGIN (?:[A-Z]+ )*PRIVATE KEY-----[\s\S]+?-----END (?:[A-Z]+ )*PRIVATE KEY-----)",
    r"[a-z][a-z0-9+.-]*://[^\s:/@]+:([^\s@/]{3,})@",
)]
_ASSIGN = re.compile(r"(?i)(?<![A-Za-z0-9_.-])[A-Za-z0-9_.-]*?(?:password|passwd|pwd|secret|token|api_?key|apikey|access_?key|"
                     r"secret_?key|private_?key)[\"']?\s*[:=]\s*[\"']?([^\s\"',;()\[\]{}]{6,})")
_ASSIGN_ZH = re.compile(r"(?:密码|口令|密钥)\s*(?:[:：]|是|为)\s*([!-~]{4,40})")
_PLACEHOLDER = re.compile(r"(?i)^(?:x+|\*+|\.+|-+|_+|<.*>|\$\{.*\}|\{\{.*\}\}|\$\w+|%\w+%|your[_-].*|changeme|change_me|none|null|nil|"
                          r"true|false|undefined|example.*|placeholder|password|secret|token|test|demo|sample|xxx.*|…+|〔.*〕|"
                          r"[A-Za-z_]\w*(?:\.[A-Za-z_]\w*)+)$")

_SURNAMES = ("王李张刘陈杨黄赵吴周徐孙马朱胡郭林罗梁宋郑谢韩唐冯董萧程曹袁邓许傅沈曾彭吕苏卢蒋蔡贾丁魏薛叶阎余潘杜戴夏钟汪田"
             "任姜范石姚谭廖邹熊陆郝孔崔邱秦江史顾侯邵孟龙万段雷钱汤尹黎易武乔贺赖龚文庞樊兰殷施陶洪翟安颜倪严牛温芦季俞章鲁葛伍韦申尤毕聂焦"
             "柴车岳齐沿梅莫庄辛管祝左涂谷祁时舒耿牟卜詹关苗凌费纪靳盛童欧甄项曲成游阳裴席卫查屈鲍覃霍翁隋植甘景薄单包司柏宁柯阮桂闵解强"
             "柳岑揭祖")
_TITLE = re.compile(rf"(?<![这那各每某该本全])[{_SURNAMES}]"
                    rf"(?:老师|教授|博导|导师|院长|校长|主任|书记|处长|科长|局长|经理|师兄|师姐|师弟|师妹|医生|护士|律师|警官|同学|博士|老板|阿姨|叔叔|总(?![{_CJK}]))(?![们])")
_ORG = re.compile(r"大学|学院|医院|研究所|研究院|科学院|中学|小学|公司|集团|银行")
_ORG_GENERIC = ("一所", "一个", "一家", "这所", "那所", "这家", "那家", "某家", "某某", "本科", "研究生", "重点", "普通", "国外", "海外",
                "外地", "本地", "老家", "别的", "其他", "其它", "附属", "教学", "省级", "市级", "县级", "综合", "一流", "名牌", "双一流",
                "好的", "所有", "不同", "各个", "很多", "原来", "以前", "现在", "目标", "理想", "科技", "互联网", "咨询", "投资", "商业",
                "国有", "民营", "私营", "外资", "合资", "上市", "大型", "中型", "小型", "跨国", "物流", "建筑", "医药", "保险", "证券",
                "中央", "地方", "农村", "城市", "社区", "专科", "三甲", "二甲", "公立", "私立", "民办", "公办", "世界", "全球", "国内",
                "国际", "知名", "著名", "顶尖", "顶级", "中医", "西医", "某", "985", "211")
_ORG_STOP = set("校好的个所进去在到上读考了是这那本该每各全整哪什们和与跟从回来要想些也都就还说能跑我你他她于向自由经被为及或、，")
_ADDR = re.compile(rf"([{_CJK}]{{1,25}}(?:路|街|大道|巷|弄|胡同)\s*\d{{1,5}}(?:[-之]\d{{1,4}})?\s*(?:号|弄)"
                   rf"(?:\s*(?:\d+(?:-\d+)*|[A-Za-z]\d*|[一二三四五六七八九十]+)\s*(?:号楼|栋|幢|单元|室|楼|座|层))*)")
_ADDR_STOP = set("我你他她的了在于是住址位到从来去和与及或、，：:")
_LABEL = re.compile(rf"^\s*([{_CJK}]{{2,3}}|[小老阿][{_CJK}])\s*[：:]")
_DOI = re.compile(r"\b10\.\d{4,9}/[^\s<>\"，。；）)]+|\bISBN[-:：\s]*[\dXx-]{10,17}", re.I)
_IMG_TLD = {"png", "jpg", "jpeg", "gif", "webp", "svg", "bmp", "tif", "tiff", "ico", "heic"}
_CTX_CARD = re.compile(r"卡号|银行卡|账号|帐号|账户|帐户|开户|储蓄卡|信用卡|借记卡|card|account", re.I)

TRIVIAL = {"", "无", "没有", "否", "是", "-", "--", "—", "/", "n/a", "na", "none", "null", "匿名", "未填写", "未填", "空", "(空)", "（空）",
           "(跳过)", "（跳过）", "不详", "不知道", "保密", "略", "其他", "其它"}

# 表头 → 整列（先匹配的优先；value 校验不过半数的列不算）
_COLS = [
    ("邮箱", r"邮箱|电子邮件|e-?mail|邮件地址"),
    ("身份证", r"身份证|证件号|身份号|idcard|id_?no"),
    ("银行卡", r"银行卡|卡号|银行账号|开户账号|bankaccount|cardno|cardnumber"),
    ("手机", r"手机|电话|联系方式|phone|mobile|^tel$|telephone"),
    ("学号", r"学号|工号|学籍号|studentid|employeeid"),
    ("账号", r"微信|^qq|qq号|wechat"),
    ("IP", r"^(?:来自|来源)?ip(?:地址|来源|address)?$"),
    ("日期", r"出生日期|出生年月|生日|birth"),
    ("车牌", r"车牌"),
    ("地址", r"地址|住址|居住地|通讯地址|address"),
    ("姓名", r"姓名|联系人|填写人|^name$|fullname|realname|^受访者$|^被访者$|^患者$"),
    ("坐标", r"经度|纬度|longitude|latitude|^lat$|^lng$|^lon$"),
]


_PH_ANY = re.compile(r"[〔【\[]\s*[^\s〔〕【】\[\]]{1,12}?\d+\s*[〕】\]]")
_PSEUDO = re.compile(r"(?i)(?:受访者|被访者|访谈对象|被试|参与者|调查对象|学生|老师|教师|患者|对象|用户|样本|编号|participant|subject|"
                     r"respondent|interviewee|user|case|p|s|t)\s*[-_#]?\s*(?:[a-z]|\d{1,4}|[甲乙丙丁戊己庚辛壬癸])")


def is_pseudo(v: str) -> bool:
    """代号（〔姓名1〕）或化名（受访者A、被试3、P01），已经不是个人信息。"""
    rest = _PH_ANY.sub("", v.strip()).strip(" ,，、;；/")
    return not rest or bool(_PSEUDO.fullmatch(rest))


def _col_value_ok(kind: str, v: str) -> bool:
    digits = sum(c.isdigit() for c in v)
    return {
        "手机": digits >= 7, "身份证": digits >= 14, "银行卡": digits >= 12, "邮箱": "@" in v,
        "学号": digits >= 4 and len(v) <= 20, "账号": 5 <= len(v) <= 30, "IP": bool(_RX["ip"].search(v)),
        "日期": digits >= 2, "车牌": 6 <= len(v) <= 10, "地址": len(v) >= 4, "坐标": digits >= 3,
        "姓名": 2 <= len(v) <= 40 and not v.replace(".", "").isdigit() and len(v.split()) <= 5
                and not re.search(rf"[{_CJK}]{{6,}}", v),
    }.get(kind, False)


def col_kind(header: str) -> str | None:
    h = re.sub(r"[\s:：*＊()（）\[\]【】?？。.、_-]", "", str(header)).lower()
    h = re.sub(r"^\d+", "", h)
    if not h or len(h) > 20:
        return None
    for kind, rx in _COLS:
        if re.search(rx, h):
            return kind
    return None

# ---------------------------------------------------------------- 打码


def mask(value: str, kind: str) -> str:
    v = value.strip()
    d = re.sub(r"\D", "", v)
    if kind == "身份证":
        return d[:4] + "*" * max(0, len(v) - 6) + v[-2:]
    if kind in ("手机", "电话"):
        return (d[:3] + "****" + d[-4:]) if len(d) >= 8 else "*" * len(v)
    if kind == "银行卡":
        return d[:4] + " **** " + d[-4:]
    if kind == "邮箱":
        user, _, dom = v.partition("@")
        return user[:1] + "***@" + dom
    if kind == "密钥":
        m = re.match(r"(sk-|AKIA|ASIA|LTAI|gh[pousr]_|github_pat_|AIza|xox[baprs]-|eyJ|-----BEGIN)", v)
        return (m[1] + v[len(m[1]):len(m[1]) + 2] + "…") if m else "******"
    if kind == "称呼":
        title = re.search(r"(老师|教授|博导|导师|院长|校长|主任|书记|处长|科长|局长|经理|师兄|师姐|师弟|师妹|医生|护士|律师|警官|同学|博士|老板|阿姨|叔叔|总)$", v)
        title = title[0] if title else ""
        return v[:1] + "*" * max(0, len(v) - 1 - len(title)) + title
    if kind == "单位":
        m = _ORG.search(v)
        suf = v[m.start():] if m else ""
        return v[:1] + "*" * max(1, len(v) - 1 - len(suf)) + suf
    if kind == "地址":
        return v[:3] + "***"
    if kind == "IP":
        p = v.split(".")
        return f"{p[0]}.*.*.{p[-1]}" if len(p) == 4 else "*.*.*.*"
    if kind == "番号":
        return "*****部队"
    if kind in ("坐标", "日期"):
        return f"（{kind}）"
    if kind == "姓名":
        return v[:1] + "*" * max(1, len(v) - 1) if re.match(f"[{_CJK}]", v) else v[:1] + "***"
    if len(v) <= 2:
        return v[:1] + "*"
    if len(v) <= 6:
        return v[:1] + "*" * (len(v) - 2) + v[-1:]
    return v[:2] + "*" * (len(v) - 4) + v[-2:]

# ---------------------------------------------------------------- 在一段文字里找


@dataclass
class Found:
    start: int
    end: int
    kind: str
    tier: str      # list（用户名单/词表）| sure | suspect
    value: str
    why: str


_RANK = {"list": 0, "sure": 1, "suspect": 2}


def _resolve(found: list[Found]) -> list[Found]:
    import bisect
    found.sort(key=lambda f: (_RANK[f.tier], -(f.end - f.start), f.start))
    taken: list[tuple[int, int]] = []
    keep = []
    for f in found:
        if f.end <= f.start:
            continue
        i = bisect.bisect_left(taken, (f.start, f.end))
        if (i and taken[i - 1][1] > f.start) or (i < len(taken) and taken[i][0] < f.end):
            continue
        taken.insert(i, (f.start, f.end))
        keep.append(f)
    return sorted(keep, key=lambda f: f.start)


def _list_rx(words) -> re.Pattern | None:
    alts = []
    for w in sorted({w for w in words if w}, key=len, reverse=True):
        e = re.escape(w)
        alts.append(rf"(?<![A-Za-z0-9]){e}(?![A-Za-z0-9])" if re.fullmatch(r"[\x00-\x7f]+", w) else e)
    return re.compile("|".join(alts), re.I) if alts else None


def _org_value(text: str, m: re.Match) -> str | None:
    i = m.start()
    while i > 0 and m.start() - i < 10 and re.match(f"[{_CJK}]", text[i - 1]) and text[i - 1] not in _ORG_STOP:
        i -= 1
    pre = text[i:m.start()]
    core, changed = pre, True
    while core and changed:
        changed = False
        for g in _ORG_GENERIC:
            if core.endswith(g):
                core, changed = core[:-len(g)], True
            if core.startswith(g):
                core, changed = core[len(g):], True
    return pre + m.group(0) if len(core) >= 2 else None


def detect(text: str, names_rx: re.Pattern | None = None, words_rx: re.Pattern | None = None) -> list[Found]:
    if not text:
        return []
    F: list[Found] = []

    def add(m, kind, tier, why, g=1):
        if tier != "list" and _PH_ANY.fullmatch(m.group(g).strip()):
            return
        F.append(Found(m.start(g), m.end(g), kind, tier, m.group(g), why))

    for rx, kind, why in ((names_rx, "姓名", "名单里的人名"), (words_rx, "词", "词表里的词")):
        if rx:
            for m in rx.finditer(text):
                add(m, kind, "list", why, 0)
    t = _DOI.sub(lambda m: " " * len(m.group()), text)
    for m in _RX["id18"].finditer(t):
        if id18_ok(m[1]):
            add(m, "身份证", "sure", "身份证号（校验位正确）")
    for m in _RX["id15"].finditer(t):
        s = m[1]
        if int(s[:2]) in _PROV and _date_ok(1900 + int(s[6:8]), int(s[8:10]), int(s[10:12])):
            add(m, "身份证", "sure", "15 位身份证号")
    for m in _RX["phone"].finditer(t):
        add(m, "手机", "sure", "手机号")
    for m in _RX["tel"].finditer(t):
        add(m, "电话", "sure", "固定电话")
    for m in _RX["card"].finditer(t):
        d = re.sub(r"\D", "", m[1])
        if not (16 <= len(d) <= 19 and luhn_ok(d)):
            continue
        if _CTX_CARD.search(t[max(0, m.start() - 20):m.start()]) or d.startswith("62"):
            add(m, "银行卡", "sure", "银行卡号（校验通过）")
        elif d[0] in "345":
            add(m, "银行卡", "suspect", "像银行卡号（校验通过，但前后没写「卡号」）")
    for m in _RX["email"].finditer(t):
        if m[2].lower() not in _IMG_TLD:
            add(m, "邮箱", "sure", "邮箱")
    for rx in _KEYS:
        for m in rx.finditer(t):
            add(m, "密钥", "sure", "密钥 / 令牌 / 密码")
    for rx in (_ASSIGN, _ASSIGN_ZH):
        for m in rx.finditer(t):
            v = m[1]
            if _PLACEHOLDER.match(v) or v.startswith(("/", "~", "./", "\\")) or t[m.end(1):m.end(1) + 1] in ("(", "[", "."):
                continue
            add(m, "密钥", "sure", "密码 / 密钥的值")
    for key, kind, why in (("stuid", "学号", "学号 / 工号"), ("im", "账号", "微信号 / QQ 号"), ("passport", "证件", "护照 / 证件号"),
                           ("plate", "车牌", "车牌号"), ("unit", "番号", "部队番号")):
        for m in _RX[key].finditer(t):
            add(m, kind, "sure", why)
    for m in _TITLE.finditer(t):
        s = m.start()
        if s and t[s - 1] in _SURNAMES:
            s -= 1
        F.append(Found(s, m.end(), "称呼", "suspect", t[s:m.end()], "姓氏 + 称呼"))
    for m in _ORG.finditer(t):
        v = _org_value(t, m)
        if v:
            F.append(Found(m.end() - len(v), m.end(), "单位", "suspect", v, "学校 / 单位名称"))
    for m in _ADDR.finditer(t):
        v = m[1]
        cut = max((i for i, c in enumerate(v) if c in _ADDR_STOP), default=-1)
        v = v[cut + 1:]
        road = re.search(r"路|街|大道|巷|弄|胡同", v)
        if road and road.start() >= 2:
            F.append(Found(m.end(1) - len(v), m.end(1), "地址", "suspect", v, "门牌地址"))
    for m in _RX["ip"].finditer(t):
        p = [int(x) for x in m[1].split(".")]
        if m[1] in ("127.0.0.1", "0.0.0.0") or p[0] in (0, 255) or max(p) < 10:
            continue
        add(m, "IP", "suspect", "IP 地址")
    for m in _RX["coord"].finditer(t):
        a, b = float(m[1]), float(m[2])
        if min(abs(a), abs(b)) >= 1 and ((abs(a) <= 90 and abs(b) <= 180) or (abs(b) <= 90 and abs(a) <= 180)):
            add(m, "坐标", "suspect", "经纬度坐标", 0)
    return _resolve(F)


def speaker_labels(texts) -> dict[str, int]:
    """访谈稿里像人名的说话人标签（姓氏开头或 小X/老X/阿X），返回 {标签: 次数}。"""
    cnt: dict[str, int] = {}
    for text in texts:
        for line in text.splitlines():
            m = _LABEL.match(line)
            if m and (m[1][0] in _SURNAMES or m[1][0] in "小老阿") and m[1] not in _NOT_LABEL:
                cnt[m[1]] = cnt.get(m[1], 0) + 1
    return {k: n for k, n in cnt.items() if n >= 2}


_NOT_LABEL = {"时间", "地点", "日期", "备注", "说明", "问题", "回答", "题目", "标题", "摘要", "结论", "方法", "结果", "讨论", "目的", "背景",
              "来源", "附件", "电话", "邮箱", "地址", "主题", "内容", "要求", "原因", "原文", "译文", "注意", "提示", "任务", "步骤",
              "老师", "同学", "学生", "师兄", "师姐", "小结", "总结", "文件", "图片", "表格", "公式", "关键词", "作者", "单位", "姓名",
              "安排", "成员", "成果", "成绩", "程序", "范围", "顾问", "江湖", "史料", "童年", "万一", "严重", "任务", "石头", "曲线",
              "阿姨", "老板", "小组", "小编", "老师们", "小时", "小计", "老家"}

# ---------------------------------------------------------------- 密级标志

_MARK_STRONG = re.compile(r"(?:绝密|机密|秘密)\s*★|★\s*(?:[1-9]|[1-3]\d)\s*年|密级\s*[:：]\s*(?!公开|无|非密|普通|[—\-/_＿\s])\S")
_MARK_TERMS = r"绝密|机密|秘密|内部资料|内部文件|内部使用|内部材料|注意保密|不得外传|严禁外传|请勿外传|涉密|TOP SECRET|SECRET|CONFIDENTIAL|RESTRICTED"
_MARK_TERM_RX = re.compile(_MARK_TERMS)
_MARK_LINE = re.compile(rf"^(?:[\s\[\]【】（）()〔〕<>《》★☆·•:：,，、;；\-—|/*]|\d+\s*年|长期|{_MARK_TERMS})+$")


def marks_in(text: str, head: bool, max_lines: int | None = None) -> list[str]:
    out = [m.group(0).strip() for m in _MARK_STRONG.finditer(text)]
    if head:
        n = 0
        for line in text.splitlines():
            s = line.strip()
            if not s:
                continue
            n += 1
            if max_lines and n > max_lines:
                break
            if len(s) <= 30 and _MARK_TERM_RX.search(s) and _MARK_LINE.match(s):
                out.append(s)
    return [m for m in dict.fromkeys(out) if not any(m != o and m in o for o in out)]

# ---------------------------------------------------------------- 读文件

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
RELS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
ODR = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

# (段落标签, 文字标签, 分隔标签→字符, 跳过的子树)；ElementTree 和 lxml 通用，脱敏写回时用同一套切分
DOCX_P = (W + "p", {W + "t", W + "delText", W + "instrText"}, {W + "tab": "\t", W + "br": "\n", W + "cr": "\n"}, {W + "pPr", W + "rPr"})
PPTX_P = (A + "p", {A + "t"}, {A + "br": "\n"}, {A + "pPr", A + "rPr", A + "endParaRPr"})
XLSX_SI = (None, {S + "t"}, {}, {S + "rPh", S + "phoneticPr", S + "rPr"})

TEXT_EXT = {".txt", ".md", ".markdown", ".json", ".jsonl", ".tex", ".bib", ".ris", ".enw", ".nbib", ".srt", ".vtt", ".lrc", ".log",
            ".yaml", ".yml", ".xml", ".html", ".htm", ".py", ".r", ".m", ".js", ".mjs", ".ts", ".sql", ".ini", ".cfg", ".conf", ".toml",
            ".properties", ".sh", ".ps1", ".bat", ".cmd", ".env", ".ipynb", ".rmd", ".qmd", ".do", ".sas", ".sps", ".java", ".c",
            ".cpp", ".h", ".go", ".rs", ".php", ".rb", ".css", ".vue", ".jsx", ".tsx", ".rtf"}
TABLE_EXT = {".csv", ".tsv"}
OOXML_EXT = {".docx": "docx", ".docm": "docx", ".xlsx": "xlsx", ".xlsm": "xlsx", ".pptx": "pptx", ".pptm": "pptx"}
SECRET_DOTFILES = {".npmrc", ".pypirc", ".netrc", ".git-credentials", ".pgpass", ".htpasswd", ".boto", ".s3cfg"}
_UNSUPPORTED = {
    **dict.fromkeys((".doc", ".wps"), "老版 Word 格式，请用 Word / WPS 另存为 .docx 后再检查"),
    **dict.fromkeys((".xls", ".et"), "老版 Excel 格式，请另存为 .xlsx 后再检查"),
    **dict.fromkeys((".ppt", ".dps"), "老版 PPT 格式，请另存为 .pptx 后再检查"),
    **dict.fromkeys((".jpg", ".jpeg", ".png", ".gif", ".bmp", ".tif", ".tiff", ".webp", ".heic"), "图片里的文字检查不了，请自己看一下有没有个人信息"),
    **dict.fromkeys((".zip", ".rar", ".7z", ".tar", ".gz", ".tgz"), "压缩包，请先解压再检查"),
    **dict.fromkeys((".mp3", ".m4a", ".wav", ".aac", ".flac", ".mp4", ".mov", ".avi", ".mkv"), "音视频检查不了"),
}
SKIP_DIRS = {".git", ".svn", "node_modules", "__pycache__", ".venv", "venv", ".idea", ".pytest_cache", ".mypy_cache"}
OUT_PREFIXES = ("敏感信息检查_", "脱敏_")


class Unsupported(Exception):
    pass


@dataclass
class Unit:
    text: str
    loc: str
    head: bool = False                 # 页眉页脚 / 开头几段：查密级标志
    lines: bool = False                # 整个文本文件，位置按行号算
    marks_only: bool = False
    cell: tuple | None = None          # 表格单元格：xlsx (工作表部件, 单元格) / csv (行, 列)
    col: tuple | None = None           # (列类型, 表头)


@dataclass
class Doc:
    ftype: str
    units: list = field(default_factory=list)
    notes: list = field(default_factory=list)
    meta: list = field(default_factory=list)       # (说明, 原值)
    tracked: bool = False
    encoding: str = ""
    delimiter: str = ""


def segments(p, spec):
    ptag, ttags, seps, skip = spec
    out = []

    def walk(el):
        for ch in el:
            tag = ch.tag
            if not isinstance(tag, str) or tag == ptag or tag in skip:
                continue
            if tag in ttags:
                out.append((ch, ch.text or ""))
            elif tag in seps:
                out.append((None, seps[tag]))
            else:
                walk(ch)
    walk(p)
    return out


def para_text(p, spec) -> str:
    return "".join(t for _, t in segments(p, spec))


def _xml(z: zipfile.ZipFile, name: str):
    try:
        data = z.read(name)
    except KeyError:
        return None
    try:
        return ET.fromstring(data)
    except ET.ParseError:
        return None
    except ImportError:  # 个别 Python 的 pyexpat 坏了，退回 lxml
        from lxml import etree
        try:
            return etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True))
        except etree.XMLSyntaxError:
            return None


def _target(base_dir: str, t: str) -> str:
    import posixpath
    return t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join(base_dir, t))


def _props(z, doc: Doc):
    for part, fields in (("docProps/core.xml", {"creator": "作者", "lastModifiedBy": "最后修改人"}),
                         ("docProps/app.xml", {"Company": "单位", "Manager": "经理"})):
        root = _xml(z, part)
        if root is None:
            continue
        for el in root:
            name = el.tag.rsplit("}", 1)[-1]
            if name in fields and (el.text or "").strip():
                doc.meta.append((f"文件属性「{fields[name]}」", el.text.strip()))


def _media_notes(names, prefix, doc):
    imgs = [n for n in names if n.startswith(prefix + "media/")]
    emb = [n for n in names if n.startswith(prefix + "embeddings/")]
    if imgs:
        doc.notes.append(f"有 {len(imgs)} 张图片，图片里的文字检查不了，请自己看一下")
    if emb:
        doc.notes.append(f"有 {len(emb)} 个嵌入的文件或表格，里面的内容检查不了")


def _num(name, rx):
    m = re.search(rx, name)
    return int(m[1]) if m and m[1] else 0


def _read_docx(z, doc):
    names = z.namelist()
    parts = [("word/document.xml", "正文")]
    for rx, label in ((r"word/header\d*\.xml", "页眉"), (r"word/footer\d*\.xml", "页脚"), (r"word/footnotes\.xml", "脚注"),
                      (r"word/endnotes\.xml", "尾注"), (r"word/comments\.xml", "批注")):
        parts += [(n, label) for n in sorted(names, key=lambda n: _num(n, r"(\d+)\.xml$")) if re.fullmatch(rx, n)]
    for part, label in parts:
        root = _xml(z, part)
        if root is None:
            continue
        if label != "批注" and any(True for t in ("ins", "del", "moveFrom", "moveTo") for _ in root.iter(W + t)):
            doc.tracked = True
        n = 0
        for p in root.iter(W + "p"):
            text = para_text(p, DOCX_P)
            if not text.strip():
                continue
            n += 1
            if label == "正文":
                doc.units.append(Unit(text, f"正文第 {n} 段", head=n <= 10))
            else:
                doc.units.append(Unit(text, label, head=label in ("页眉", "页脚")))
        if label in ("页眉", "页脚"):
            for el in root.iter():
                if isinstance(el.tag, str) and el.tag.endswith("}textpath") and el.get("string"):
                    doc.units.append(Unit(el.get("string"), "水印", head=True))
        if label == "批注":
            for c in root.iter(W + "comment"):
                if c.get(W + "author"):
                    doc.meta.append(("批注人", c.get(W + "author")))
    root = _xml(z, "word/people.xml")
    if root is not None:
        for el in root.iter():
            for k, v in el.attrib.items():
                if k.endswith("}author") and v:
                    doc.meta.append(("修订 / 批注人", v))
    for n in names:
        if re.fullmatch(r"word/_rels/[^/]+\.rels", n):
            root = _xml(z, n)
            for rel in (root if root is not None else []):
                if rel.get("TargetMode") == "External" and rel.get("Target"):
                    doc.units.append(Unit(rel.get("Target"), "超链接地址"))
    _media_notes(names, "word/", doc)
    if doc.tracked:
        doc.notes.append("有修订记录（修订痕迹里可能留着删掉的原文）")


def _xlsx_value(v: str) -> str:
    if re.fullmatch(r"-?\d+(?:\.\d+)?[Ee]\+?\d+", v):
        try:
            f = float(v)
            if f.is_integer() and abs(f) < 1e16:
                return str(int(f))
        except ValueError:
            pass
    return v


def _col_letters(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _read_xlsx(z, doc):
    names = z.namelist()
    sst = []
    root = _xml(z, "xl/sharedStrings.xml")
    if root is not None:
        sst = [para_text(si, XLSX_SI) for si in root.iter(S + "si")]
    wb = _xml(z, "xl/workbook.xml")
    rels = {}
    rr = _xml(z, "xl/_rels/workbook.xml.rels")
    for rel in (rr if rr is not None else []):
        rels[rel.get("Id")] = rel.get("Target", "")
    for sh in (wb.iter(S + "sheet") if wb is not None else []):
        name, state = sh.get("name", ""), sh.get("state", "visible")
        part = _target("xl", rels.get(sh.get(ODR + "id"), ""))
        root = _xml(z, part)
        if root is None:
            continue
        if state != "visible":
            doc.notes.append(f"有隐藏的工作表「{name}」（也检查了）")
        cells, r_auto = {}, 0
        for row in root.iter(S + "row"):
            r_auto = int(row.get("r") or r_auto + 1)
            c_auto = 0
            for c in row.findall(S + "c"):
                ref = c.get("r")
                m = re.fullmatch(r"([A-Z]+)(\d+)", ref or "")
                col = 0
                if m:
                    for ch in m[1]:
                        col = col * 26 + ord(ch) - 64
                else:
                    col = c_auto + 1
                    ref = f"{_col_letters(col)}{r_auto}"
                c_auto = col
                t, v = c.get("t"), c.find(S + "v")
                if t == "s":
                    try:
                        text = sst[int(v.text)]
                    except (TypeError, ValueError, IndexError, AttributeError):
                        continue
                elif t == "inlineStr":
                    isel = c.find(S + "is")
                    text = para_text(isel, XLSX_SI) if isel is not None else ""
                elif t in ("b", "e"):
                    continue
                else:
                    text = _xlsx_value(v.text or "") if v is not None else ""
                if text.strip():
                    cells[(r_auto, col)] = (text, (part, ref), f"「{name}」{ref}")
        _table_units(doc, cells)
        hf = root.find(S + "headerFooter")
        for el in (hf if hf is not None else []):
            s = re.sub(r'&(?:"[^"]*"|\d+|[A-Za-z&])', " ", el.text or "")
            if s.strip():
                doc.units.append(Unit(s, f"「{name}」页眉页脚", head=True))
    for n in sorted(names):
        if re.fullmatch(r"xl/comments\d*\.xml|xl/comments/[^/]+\.xml", n):
            root = _xml(z, n)
            for a in (root.iter(S + "author") if root is not None else []):
                if (a.text or "").strip():
                    doc.meta.append(("批注人", a.text.strip()))
            for cm in (root.iter(S + "comment") if root is not None else []):
                tx = cm.find(S + "text")
                if tx is not None:
                    doc.units.append(Unit(para_text(tx, XLSX_SI), f"批注 {cm.get('ref', '')}"))
        elif re.fullmatch(r"xl/threadedComments/[^/]+\.xml", n):
            root = _xml(z, n)
            for el in (root.iter() if root is not None else []):
                if isinstance(el.tag, str) and el.tag.endswith("}text") and (el.text or "").strip():
                    doc.units.append(Unit(el.text, "批注"))
        elif re.fullmatch(r"xl/persons/[^/]+\.xml", n):
            root = _xml(z, n)
            for el in (root.iter() if root is not None else []):
                if el.get("displayName"):
                    doc.meta.append(("批注人", el.get("displayName")))
        elif re.fullmatch(r"xl/drawings/drawing\d+\.xml", n):
            root = _xml(z, n)
            for p in (root.iter(A + "p") if root is not None else []):
                t = para_text(p, PPTX_P)
                if t.strip():
                    doc.units.append(Unit(t, "图形里的文字"))
    _media_notes(names, "xl/", doc)


def _read_pptx(z, doc):
    names = z.namelist()
    for rx, label in ((r"ppt/slides/slide(\d+)\.xml", "第 {} 页幻灯片"), (r"ppt/notesSlides/notesSlide(\d+)\.xml", "备注 {}"),
                      (r"ppt/diagrams/data(\d+)\.xml", "SmartArt {}"), (r"ppt/comments/[^/]*?(\d*)\.xml", "批注")):
        for n in sorted((n for n in names if re.fullmatch(rx, n)), key=lambda n: _num(n, rx)):
            root = _xml(z, n)
            if root is None:
                continue
            loc = label.format(_num(n, rx))
            for p in root.iter(A + "p"):
                t = para_text(p, PPTX_P)
                if t.strip():
                    doc.units.append(Unit(t, loc, head=label.startswith("第")))
            if label == "批注":
                for el in root.iter():
                    if isinstance(el.tag, str) and el.tag.endswith("}text") and (el.text or "").strip():
                        doc.units.append(Unit(el.text, loc))
    for n in ("ppt/commentAuthors.xml", "ppt/authors.xml"):
        root = _xml(z, n)
        for el in (root.iter() if root is not None else []):
            if el.get("name"):
                doc.meta.append(("批注人", el.get("name")))
    _media_notes(names, "ppt/", doc)


def _table_units(doc: Doc, cells: dict, csv_mode: bool = False):
    """cells: {(行, 列): (文字, 单元格标识, 位置)}。认表头，整列是个人信息的列标上类型。"""
    by_row: dict[int, list[int]] = {}
    for r, c in cells:
        by_row.setdefault(r, []).append(c)
    rows = sorted(by_row)
    header_r = next((r for r in rows[:10] if len(by_row[r]) >= 2), None)
    kinds = {}
    if header_r is not None:
        for c in by_row[header_r]:
            k = col_kind(cells[(header_r, c)][0])
            if k:
                kinds[c] = (k, cells[(header_r, c)][0].strip())
        for c, (k, _) in list(kinds.items()):
            vals = [cells[(r, c)][0].strip() for r in rows if r > header_r and (r, c) in cells]
            vals = [v for v in vals if v.lower() not in TRIVIAL]
            if not vals or sum(_col_value_ok(k, v) for v in vals) * 2 < len(vals):
                del kinds[c]
    seen = 0
    for r in rows:
        for c in sorted(by_row[r]):
            text, cid, loc = cells[(r, c)]
            seen += 1
            col = kinds.get(c) if header_r is not None and r > header_r else None
            if csv_mode and header_r is not None and r > header_r and (header_r, c) in cells:
                loc = f"第 {r} 行「{cells[(header_r, c)][0].strip()[:12]}」"
            doc.units.append(Unit(text, loc, head=seen <= 10, cell=cid, col=col))


def read_text_file(path: Path) -> tuple[str, str] | None:
    """返回（文字, 编码）；二进制文件返回 None。"""
    b = path.read_bytes()
    if b[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return b.decode("utf-16"), "utf-16"
    if b"\x00" in b[:8192]:
        return None
    if b.startswith(b"\xef\xbb\xbf"):
        return b[3:].decode("utf-8", errors="replace"), "utf-8-sig"
    try:
        return b.decode("utf-8"), "utf-8"
    except UnicodeDecodeError:
        pass
    try:
        return b.decode("gb18030"), "gb18030"
    except UnicodeDecodeError:
        return b.decode("utf-8", errors="replace"), "utf-8"


def csv_dialect(text: str, ext: str) -> str:
    if ext == ".tsv":
        return "\t"
    try:
        return csv.Sniffer().sniff(text[:8192], delimiters=",;\t|").delimiter
    except csv.Error:
        return ","


def _pdf_pages(path: Path):
    """返回 (作者, 逐页文字的迭代器)。优先 pypdfium2，其他技能没装时退回 PyMuPDF / pypdf。"""
    try:
        import pypdfium2 as pdfium
    except ImportError:
        pdfium = None
    if pdfium:
        try:
            pdf = pdfium.PdfDocument(str(path))
        except Exception:  # noqa: BLE001
            raise Unsupported("PDF 打不开（可能设了密码或文件损坏）") from None

        def pages():
            try:
                for i in range(len(pdf)):
                    page = pdf[i]
                    tp = page.get_textpage()
                    yield tp.get_text_range()
                    tp.close()
                    page.close()
            finally:
                pdf.close()
        return (pdf.get_metadata_dict() or {}).get("Author", ""), pages()
    try:
        import pymupdf
    except ImportError:
        pymupdf = None
    if pymupdf:
        try:
            pdf = pymupdf.open(str(path))
        except Exception:  # noqa: BLE001
            raise Unsupported("PDF 打不开（可能设了密码或文件损坏）") from None

        def pages():
            with pdf:
                for page in pdf:
                    yield page.get_text()
        return (pdf.metadata or {}).get("author", ""), pages()
    try:
        from pypdf import PdfReader
    except ImportError:
        raise Unsupported("没有读 PDF 的组件，PDF 没有检查") from None
    try:
        pdf = PdfReader(str(path))
        author = str((pdf.metadata or {}).get("/Author", "") or "")
    except Exception:  # noqa: BLE001
        raise Unsupported("PDF 打不开（可能设了密码或文件损坏）") from None
    return author, (p.extract_text() or "" for p in pdf.pages)


def _read_pdf(path: Path, doc: Doc):
    author, pages = _pdf_pages(path)
    empty = []
    author = (author or "").strip()
    if author:
        doc.meta.append(("文件属性「作者」", author))
    for i, text in enumerate(pages):
        text = text.replace("\r\n", "\n").replace("\r", "\n")
        if len(text.strip()) < 20:
            empty.append(i + 1)
            continue
        lines = [ln for ln in text.split("\n") if ln.strip()]
        doc.units.append(Unit(text, f"第 {i + 1} 页"))
        doc.units.append(Unit("\n".join(lines[:3] + lines[-3:]), f"第 {i + 1} 页页眉页脚", head=True, marks_only=True))
    if empty:
        pages = "、".join(map(str, empty[:10])) + ("等" if len(empty) > 10 else "")
        doc.notes.append(f"第 {pages} 页没有文字层（扫描件或图片），这些页检查不了")


def file_type(path: Path) -> str | None:
    name, ext = path.name.lower(), path.suffix.lower()
    if ext in OOXML_EXT:
        return OOXML_EXT[ext]
    if ext in TABLE_EXT:
        return "csv"
    if ext == ".pdf":
        return "pdf"
    if ext in TEXT_EXT or name.startswith(".env") or name in SECRET_DOTFILES or (not ext and not name.startswith(".")):
        return "text"
    return None


def read_doc(path: Path) -> Doc:
    ft = file_type(path)
    ext = path.suffix.lower()
    if ft is None:
        raise Unsupported(_UNSUPPORTED.get(ext, "不认识的文件类型，没有检查"))
    doc = Doc(ft)
    if ft in ("docx", "xlsx", "pptx"):
        try:
            z = zipfile.ZipFile(path)
        except zipfile.BadZipFile:
            raise Unsupported("打不开（可能设了打开密码或文件损坏）。去掉密码后再检查") from None
        with z:
            {"docx": _read_docx, "xlsx": _read_xlsx, "pptx": _read_pptx}[ft](z, doc)
            _props(z, doc)
    elif ft == "pdf":
        _read_pdf(path, doc)
    else:
        got = read_text_file(path)
        if got is None:
            raise Unsupported("不是文字文件，没有检查")
        text, doc.encoding = got
        if ft == "csv":
            doc.delimiter = csv_dialect(text, ext)
            cells = {}
            for r, row in enumerate(csv.reader(io.StringIO(text, newline=""), delimiter=doc.delimiter), 1):
                for c, v in enumerate(row, 1):
                    if v.strip():
                        cells[(r, c)] = (v, (r, c), f"第 {r} 行第 {c} 列")
            _table_units(doc, cells, csv_mode=True)
        else:
            doc.units.append(Unit(text, "", lines=True))
    return doc

# ---------------------------------------------------------------- 扫描


@dataclass
class Hit:
    kind: str
    tier: str                      # sure | suspect（名单、词表里的算 sure）
    value: str
    loc: str
    why: str
    cell: tuple | None = None      # 表格整列：整格换掉
    sweep: bool = True             # 这个值在所有文件里都换掉


@dataclass
class FileScan:
    path: Path
    rel: str
    show: str = ""                                 # 打码后的路径，只用这个显示
    ftype: str = ""
    hits: list = field(default_factory=list)
    marks: list = field(default_factory=list)      # (位置, 标志原文)
    notes: list = field(default_factory=list)
    meta: list = field(default_factory=list)       # (说明, 原值)
    tracked: bool = False
    error: str = ""
    encoding: str = ""
    delimiter: str = ""

    @property
    def sure(self):
        return [h for h in self.hits if h.tier == "sure"]

    @property
    def suspect(self):
        return [h for h in self.hits if h.tier == "suspect"]


NO_SWEEP = {"地址", "单位", "坐标", "日期", "IP"}


def sweepable(v: str) -> bool:
    return len(v) >= 2 if re.search(f"[{_CJK}]", v) else len(v) >= 3


def _line_loc(text: str, pos: int) -> str:
    return f"第 {text.count(chr(10), 0, max(pos, 0)) + 1} 行"


def list_regex(items) -> re.Pattern | None:
    return _list_rx([w for w in items if w and sweepable(w)])


def path_masker(scans, names=()):
    """文件名、文件夹名里也可能有人名、号码：显示路径前按名单和扫出来的确定项打码（＊ 是全角，Windows 文件夹名也能用）。"""
    vals: dict[str, str] = {}
    for n in names:
        if n and sweepable(n):
            vals.setdefault(n.lower(), "姓名")
    for s in scans:
        for h in s.sure:
            if sweepable(h.value) and h.kind not in ("坐标", "日期"):
                vals.setdefault(h.value.lower(), h.kind)
    rx = _list_rx(vals)

    def f(text: str) -> str:
        F = [(m.start(), m.end(), vals.get(m.group().lower(), "姓名")) for m in rx.finditer(text)] if rx else []
        F += [(x.start, x.end, x.kind) for x in detect(text) if x.tier == "sure"]
        F.sort(key=lambda x: (x[0], -(x[1] - x[0])))
        out, pos = [], 0
        for a, b, k in F:
            if a < pos:
                continue
            out += [text[pos:a], mask(text[a:b], k).replace("*", "＊")]
            pos = b
        out.append(text[pos:])
        return "".join(out)
    return f


def scan_doc(doc: Doc, fs: FileScan, names_rx=None, words_rx=None, mode: str = "full"):
    seen, mseen = set(), set()

    def add(h: Hit):
        k = (h.kind, h.value, h.loc, h.cell)
        if k not in seen:
            seen.add(k)
            fs.hits.append(h)

    for u in doc.units:
        for mk in marks_in(u.text, u.head or u.lines, 10 if u.lines else None):
            loc = u.loc or _line_loc(u.text, u.text.find(mk))
            if (loc, mk) not in mseen:
                mseen.add((loc, mk))
                fs.marks.append((loc, mk))
        if mode != "full" or u.marks_only:
            continue
        if u.col:
            v = u.text.strip()
            if v.lower() in TRIVIAL or len(v) < 2 or is_pseudo(v):
                continue
            kind, header = u.col
            if kind == "手机" and "@" in v:
                kind = "邮箱"
            add(Hit(kind, "sure", v, u.loc, f"「{header[:12]}」这一列", cell=u.cell,
                    sweep=kind not in NO_SWEEP and sweepable(v)))
            continue
        for f in detect(u.text, names_rx, words_rx):
            loc = _line_loc(u.text, f.start) if u.lines else u.loc
            add(Hit(f.kind, "sure" if f.tier == "list" else f.tier, f.value, loc, f.why, sweep=f.kind not in NO_SWEEP))
    if mode == "full":
        for label, n in speaker_labels(u.text for u in doc.units if not u.cell and not u.marks_only).items():
            if not (names_rx and names_rx.fullmatch(label)):
                add(Hit("姓名", "suspect", label, "说话人标签", f"说话人标签，出现 {n} 次"))


def scan_file(path: Path, rel: str = "", names_rx=None, words_rx=None, mode: str = "full") -> FileScan:
    fs = FileScan(path, rel or path.name)
    try:
        doc = read_doc(path)
    except Unsupported as e:
        fs.error = str(e)
        return fs
    except PermissionError:
        fs.error = "没有权限读取（可能正在别的程序里打开着）"
        return fs
    except Exception as e:  # noqa: BLE001
        fs.error = f"读取出错（{type(e).__name__}），没有检查"
        return fs
    fs.ftype, fs.notes, fs.meta, fs.tracked = doc.ftype, doc.notes, doc.meta, doc.tracked
    fs.encoding, fs.delimiter = doc.encoding, doc.delimiter
    scan_doc(doc, fs, names_rx, words_rx, mode)
    return fs


def collect_files(paths) -> tuple[list[tuple[Path, str]], list[str]]:
    """展开文件夹。返回 [(文件, 相对显示名)]，以及找不到的路径。"""
    import os
    out, missing, seen = [], [], set()
    for s in paths:
        p = Path(str(s)).expanduser()
        if not p.exists():
            missing.append(str(s))
            continue
        p = p.resolve()
        if p.is_file():
            items = [(p, p.name)]
        else:
            items = []
            for root, dirs, files in os.walk(p):
                dirs[:] = sorted(d for d in dirs if d not in SKIP_DIRS and not d.startswith(".") and not d.startswith(OUT_PREFIXES))
                for f in sorted(files):
                    low = f.lower()
                    if f.startswith("~$") or (f.startswith(".") and not (low.startswith(".env") or low in SECRET_DOTFILES)):
                        continue
                    fp = Path(root) / f
                    items.append((fp, str(fp.relative_to(p.parent))))
        for fp, rel in items:
            if fp not in seen:
                seen.add(fp)
                out.append((fp, rel))
    return out, missing


def scan_paths(paths, names=(), words=(), mode: str = "full", on_file=None) -> tuple[list[FileScan], list[str]]:
    files, missing = collect_files(paths)
    nrx, wrx = list_regex(names), list_regex(words)
    scans = []
    for fp, rel in files:
        if on_file:
            on_file(rel)
        scans.append(scan_file(fp, rel, nrx, wrx, mode))
    show = path_masker(scans, names)
    for s in scans:
        s.show = show(s.rel)
    return scans, missing


def count_kinds(hits) -> str:
    cnt: dict[str, int] = {}
    for h in hits:
        cnt[h.kind] = cnt.get(h.kind, 0) + 1
    return "、".join(f"{k} {n}" for k, n in sorted(cnt.items(), key=lambda x: -x[1]))


def allowed(s: FileScan, allow) -> bool:
    """--not-classified 可以写真实文件名，也可以写打码后显示的名字（Codex 只看得到后者）。"""
    return bool({s.path.name, s.rel, s.show, Path(s.show).name} & set(allow))


def classified_files(scans, not_classified=()) -> list[FileScan]:
    allow = {str(x).strip() for x in not_classified}
    return [s for s in scans if s.marks and not allowed(s, allow)]


def guard(paths, ok: bool = False, not_classified=(), mode: str = "full", out=print) -> bool:
    """其他技能把用户文件发给 AI 之前调用。返回 False 时技能要停下：不调用 AI、不扣费。
    mode="full" 查个人信息、密钥和密级标志；mode="marks" 只查密级标志（公开发表的文献用）。"""
    scans, _ = scan_paths(paths, mode=mode)
    bad = classified_files(scans, not_classified)
    if bad:
        out("⛔ 下面的文件有密级标志，不能发给 AI 处理：")
        for s in bad[:20]:
            loc, mk = s.marks[0]
            out(f"  {s.show}（{loc}）：「{mk}」")
        out("涉密文件请不要用 AI 处理。如果确认是误报（比如标题里正好有「秘密」两个字），请用户逐个确认，"
            "然后原命令加 --not-classified <文件名> 重新运行（每个文件写一次）。还没有开始处理，也没有扣费。")
        return False
    if mode != "full":
        return True
    unread = [s for s in scans if s.error]
    if unread:
        out(f"有 {len(unread)} 个文件没能检查个人信息：" + "；".join(f"{s.show}（{s.error}）" for s in unread[:5])
            + ("等" if len(unread) > 5 else ""))
    sure = [(s, h) for s in scans for h in s.sure]
    sus = sum(len(s.suspect) for s in scans)
    if sure and not ok:
        out(f"⚠ 文件里有 {len(sure)} 处个人信息或密钥（{count_kinds(h for _, h in sure)}），处理时会随文件内容发给 AI。例如：")
        firsts = list({h.kind: (s, h) for s, h in reversed(sure)}.values())[::-1]
        for s, h in (firsts + [x for x in sure if x not in firsts])[:6]:
            out(f"  {s.show}（{h.loc}）：{h.kind} {mask(h.value, h.kind)}")
        out("建议先用「敏感信息检查」技能生成脱敏副本，再用副本运行本技能；"
            "如果用户确认这些内容可以发给 AI，原命令加 --privacy-ok 重新运行。还没有开始处理，也没有扣费。")
        out("Codex：先把上面的类别和数量告诉用户，让用户选「先脱敏」还是「确认可以发给 AI」；"
            "用户明确同意之前不要加 --privacy-ok，也不要自己打开这些文件看。")
        return False
    if sure:
        out(f"用户已确认可以发给 AI：文件里有 {len(sure)} 处个人信息（{count_kinds(h for _, h in sure)}），照常处理。")
    if sus:
        out(f"另有 {sus} 处疑似个人信息（姓氏+称呼、单位名称等），没有拦；需要的话先用「敏感信息检查」技能看一下。")
    return True


BLOCKED = 4  # guard 拦下时的退出码：还没开始处理、没有扣费


def add_args(p, full: bool = True):
    """给其他技能的子命令加 --not-classified（full 模式再加 --privacy-ok）。"""
    if full:
        p.add_argument("--privacy-ok", action="store_true",
                       help="用户已确认文件里的个人信息可以发给 AI（必须先问过用户）")
    p.add_argument("--not-classified", action="append", default=[], metavar="文件名",
                   help="用户确认不是涉密文件的，逐个放行（每个文件写一次）")


def require(a, paths, mode: str = "full"):
    """按 add_args 加的参数调用 guard；拦下时直接以退出码 BLOCKED 结束（还没处理、没扣费）。"""
    import sys
    sys.stdout.flush()
    if not guard([p for p in paths if p], ok=getattr(a, "privacy_ok", False),
                 not_classified=getattr(a, "not_classified", None) or (), mode=mode):
        sys.stdout.flush()
        sys.exit(BLOCKED)
