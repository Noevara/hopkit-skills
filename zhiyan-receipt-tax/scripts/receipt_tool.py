"""报销发票与个税整理：电子发票（PDF、XML、OFD）和发票照片整理成报销表；专项附加扣除清单和年度汇算估算。

  scan 发票文件或文件夹 ... [--out 发票整理] [--unit 单位.json] [--within 365] [--confirm] [--no-ocr]
       写「发票整理_汇总.md」「发票明细_打码.csv」「报销明细.xlsx」「报销包/」「合并打印.pdf」
       退出码 0 没有要核对的，2 有要核对的，3 有识别失败的（原命令再跑一次），4 识别费用要先确认（没扣费），1 出错
  find --keyword 滴滴 [--dir 发票整理]                         在打过码的发票明细里查几张
  tax checklist --json 情况.json [--out 个税整理]              专项附加扣除清单
  tax estimate --json 收入.json [--out 个税整理]               年度汇算大约补税还是退税
  doctor                                                        查依赖和密钥（不扣费）
电子发票只在本机读，不上传；照片和扫描件要上传到识别服务，先报费用。输出里的个人换成〔个人N〕。
"""
from __future__ import annotations

import argparse
import csv
import datetime as _dt
import hashlib
import io
import json
import os
import re
import shutil
import sys
import time
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import zhiyan_cost  # noqa: E402
import zy_privacy as zp  # noqa: E402
import zy_spend  # noqa: E402

D = Decimal
CENT = D("0.01")
ZERO = D("0.00")
MAP_NAME = "对照表_请勿发给AI.json"
SUMMARY = "发票整理_汇总.md"
DETAIL = "发票明细_打码.csv"
XLSX = "报销明细.xlsx"
PACK = "报销包"
MERGED = "合并打印.pdf"
PROGRESS = "识别进度.json"
MODEL = os.environ.get("ZHIYAN_OCR_MODEL", "gpt-5.6-terra")
PRICE_LO, PRICE_HI = 0.01, 0.03
WORKERS = 4
MAX_SIDE = 2048
STD_PATH = HERE.parent / "references" / "个税标准.json"

INV_EXT = {".pdf", ".xml", ".ofd"}
IMG_EXT = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff"}
NO_EXT = {
    ".zip": "压缩包请先自己解压，再把解压出的文件给我", ".rar": "压缩包请先自己解压", ".7z": "压缩包请先自己解压",
    ".heic": "苹果手机的 HEIC 照片请先转成 JPG（相册里分享时选「最兼容」，或截个图）",
    ".heif": "HEIC / HEIF 照片请先转成 JPG",
    ".doc": "Word 文件不是发票，跳过", ".docx": "Word 文件不是发票，跳过",
    ".xls": "表格不是发票，跳过", ".xlsx": "表格不是发票，跳过", ".csv": "表格不是发票，跳过",
    ".txt": "文本文件不是发票，跳过", ".md": "文本文件不是发票，跳过",
}
OUR_FILES = {SUMMARY, DETAIL, XLSX, MERGED, PROGRESS, MAP_NAME}


def _n(s) -> str:
    return unicodedata.normalize("NFKC", "" if s is None else str(s))


def fmt(x) -> str:
    return f"{D(x).quantize(CENT, ROUND_HALF_UP):,.2f}"


def q2(x) -> Decimal:
    return D(x).quantize(CENT, ROUND_HALF_UP)


_ALNUM = re.compile(r"(?<![A-Za-z0-9])[A-Za-z0-9]{8,}(?![A-Za-z0-9])")


def _orderish(tok: str) -> bool:
    flips = sum(a.isdigit() != b.isdigit() for a, b in zip(tok, tok[1:]))
    return sum(c.isdigit() for c in tok) >= 3 and flips >= 4


def _mask(s: str) -> str:
    out = s or ""
    for f in sorted(zp.detect(out), key=lambda f: -f.start):
        if f.tier != "suspect" and f.kind not in ("单位", "IP", "坐标", "日期"):
            out = out[:f.start] + zp.mask(f.value, f.kind) + out[f.end:]
    out = _ALNUM.sub(lambda m: m[0][:2] + "****" + m[0][-4:] if _orderish(m[0]) else m[0], out)
    return re.sub(r"\d{8,}", lambda m: m[0][:2] + "****" + m[0][-4:], out)


def _cut(s: str, n: int = 40) -> str:
    s = re.sub(r"\s+", " ", s or "").strip()
    return s if len(s) <= n else s[:n] + "…"


def money(v) -> Decimal | None:
    if v is None or isinstance(v, bool):
        return None
    s = _n(v).strip()
    s = re.sub(r"[,\s¥$元]|RMB|CNY", "", s, flags=re.I)
    m = re.fullmatch(r"([+-]?)(\d+(?:\.\d+)?)", s)
    if not m:
        return None
    x = q2(m[2])
    return -x if m[1] == "-" else x


_CN_D = {"零": 0, "壹": 1, "贰": 2, "叁": 3, "肆": 4, "伍": 5, "陆": 6, "柒": 7, "捌": 8, "玖": 9}
_CN_U = {"拾": 10, "佰": 100, "仟": 1000}


def cn_money(s: str) -> Decimal | None:
    """价税合计（大写）转数字：壹佰零陆圆伍角整 → 106.50；⊗、负 开头是负数（红字发票）。"""
    s = re.sub(r"\s", "", _n(s))
    if not s:
        return None
    neg = s[0] in "⊗负"
    s = s.lstrip("⊗负").replace("元", "圆").rstrip("整正")
    yuan, frac = (s.split("圆", 1) if "圆" in s else ("", s) if re.search("[角分]", s) else (s, ""))
    total = section = num = 0
    for ch in yuan:
        if ch in _CN_D:
            num = _CN_D[ch]
        elif ch in _CN_U:
            section += (num or 1) * _CN_U[ch]
            num = 0
        elif ch == "万":
            total += (section + num) * 10000
            section = num = 0
        elif ch == "亿":
            total = (total + section + num) * 100000000
            section = num = 0
        else:
            return None
    val = D(total + section + num)
    prev = None
    for ch in frac:
        if ch in _CN_D:
            prev = _CN_D[ch]
        elif ch == "角" and prev is not None:
            val += D(prev) / 10
            prev = None
        elif ch == "分" and prev is not None:
            val += D(prev) / 100
            prev = None
        elif ch not in "整正":
            return None
    val = q2(val)
    return -val if neg else val


_DATE_RX = re.compile(r"(20\d\d)\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})|(?<!\d)(20\d\d)(\d\d)(\d\d)(?!\d)")


def _date(s) -> _dt.date | None:
    m = _DATE_RX.search(_n(s))
    if not m:
        return None
    y, mo, d = (m[1], m[2], m[3]) if m[1] else (m[4], m[5], m[6])
    try:
        return _dt.date(int(y), int(mo), int(d))
    except ValueError:
        return None


def _table(head, rows):
    out = ["| " + " | ".join(head) + " |", "|" + "---|" * len(head)]
    out += ["| " + " | ".join(str(c).replace("|", "/").replace("\n", " ") for c in r) + " |" for r in rows]
    return "\n".join(out)


def _disclaimer() -> str:
    try:
        import zy_life
        return zy_life.disclaimer("tax")
    except Exception:  # noqa: BLE001
        return ("税额是按你提供的数字和文中写明的标准估算的，以个人所得税 App 的计算结果为准；"
                "本技能不代为申报，发票能不能报以单位财务规定为准。")


class UserError(Exception):
    pass

# ================================================================ 发票


@dataclass
class Inv:
    src: Path
    fmt: str                      # xml / ofd / pdf / 识别
    pages: list = field(default_factory=list)   # PDF 里的第几页（从 0 开始）；图片是帧号
    kind: str = ""
    code: str = ""
    number: str = ""
    date: _dt.date | None = None
    buyer: str = ""
    buyer_tax: str = ""
    seller: str = ""
    seller_tax: str = ""
    items: list = field(default_factory=list)   # [{"name", "short", "amount", "rate", "tax"}]
    amount: Decimal | None = None
    tax: Decimal | None = None
    total: Decimal | None = None
    total_cn: str = ""
    note: str = ""
    red: bool = False
    blue_no: str = ""
    passenger: str = ""
    route: str = ""
    ocr: bool = False
    issues: list = field(default_factory=list)  # [(类型, 说明)]
    cat: str = ""
    cat_from: str = ""
    counted: str = "是"
    seq: int = 0
    copies: list = field(default_factory=list)  # 同一张票的其他文件 [Inv]
    dup_of: "Inv | None" = None
    shown_src: str = ""
    shown_seller: str = ""
    shown_buyer: str = ""
    shown_item: str = ""
    shown_note: str = ""

    def key(self) -> str:
        return f"{self.code}-{self.number}" if self.number else ""

    def issue(self, kind: str, text: str):
        if (kind, text) not in self.issues:
            self.issues.append((kind, text))

    def item_text(self) -> str:
        if self.route:
            return self.route
        names = [i["name"] for i in self.items if i.get("name")]
        return "；".join(dict.fromkeys(names))

    def src_name(self) -> str:
        if self.fmt in ("pdf", "识别") and self.src.suffix.lower() == ".pdf" and self.pages and _pdf_count(self.src) > 1:
            return f"{self.src.name} 第 {'、'.join(str(p + 1) for p in self.pages)} 页"
        return self.src.name


_PDF_N: dict[str, int] = {}


def _pdf_count(path: Path) -> int:
    k = str(path)
    if k not in _PDF_N:
        try:
            import pypdfium2 as pdfium
            doc = pdfium.PdfDocument(str(path))
            _PDF_N[k] = len(doc)
            doc.close()
        except Exception:  # noqa: BLE001
            _PDF_N[k] = 1
    return _PDF_N[k]


KINDS = [(r"铁路电子客票", "铁路电子客票"), (r"航空运输电子客票行程单", "航空电子行程单"),
         (r"电子发票\s*\(\s*增值税专用发票\s*\)", "数电专票"), (r"电子发票\s*\(\s*普通发票\s*\)", "数电普票"),
         (r"增值税电子专用发票", "增值税电子专用发票"), (r"增值税电子普通发票", "增值税电子普通发票"),
         (r"增值税专用发票", "增值税专用发票"), (r"增值税普通发票", "增值税普通发票"),
         (r"出租汽?车(?:专用)?发票|出租车票", "出租车票"), (r"定额发票", "定额发票")]


def _kind(t: str) -> str:
    for rx, name in KINDS:
        if re.search(rx, t):
            return name
    return ""


_AMT = r"-?[\d,]+\.\d{2}"
_RATE = re.compile(r"^-?\d{1,2}(?:\.\d+)?%$|^免税$|^不征税$|^\*+$")
_BLUE_RX = re.compile(r"(?:对应(?:正数|蓝字)(?:数电)?发票(?:代码\s*[:：]?\s*\d+\s*)?号码|被红冲蓝字(?:数电)?发票号码|蓝字(?:数电)?发票号码)"
                      r"\s*[:：]?\s*(\d{8,20})")
_CN_RUN = r"[⊗负]?\s*[零壹贰叁肆伍陆柒捌玖][零壹贰叁肆伍陆柒捌玖拾佰仟万亿圆元角分整正\s]*[圆元角分整正]"


def _rate_str(v) -> str:
    s = _n(v).strip()
    if not s:
        return ""
    if re.fullmatch(r"0?\.\d+|0|1", s):
        return f"{float(s) * 100:g}%"
    return s


def _items_from_lines(t: str) -> list[dict]:
    out = []
    lines = t.splitlines()
    for k, line in enumerate(lines):
        m = re.search(r"\*([^*\n]{1,20})\*(.*)", line)
        if not m:
            continue
        short, toks = m[1].strip(), m[2].split()
        name = f"*{short}*" + (toks[0] if toks and money(toks[0]) is None and not _RATE.match(toks[0]) else "")
        # 项目名称太长会折到下一行（只有几个字、没有数字和冒号），接回去
        nxt = lines[k + 1].strip() if k + 1 < len(lines) else ""
        if (not name.endswith("*") and re.fullmatch(r"[一-鿿（）()·\-]{1,12}", nxt)
                and nxt not in ("备", "注", "备注")
                and not re.search(r"合\s*计|价税|开票|收款|复核|信息", nxt)):
            name += nxt
        amount = tax = None
        rate = ""
        for j in range(len(toks) - 1, -1, -1):
            if _RATE.match(toks[j]) and j > 0 and money(toks[j - 1]) is not None:
                rate = toks[j]
                amount = money(toks[j - 1])
                tax = money(toks[j + 1]) if j + 1 < len(toks) else None
                if tax is None and (rate in ("免税", "不征税") or rate.startswith("*")):
                    tax = ZERO
                break
        if amount is None:
            nums = [money(x) for x in toks if money(x) is not None and "." in x]
            amount = nums[-1] if nums else None
        out.append({"name": name, "short": short, "amount": amount, "rate": rate, "tax": tax})
    return out


def _first_number(t: str, rx: str) -> str:
    for m in re.finditer(rx, t):
        before = t[max(0, m.start() - 8):m.start()]
        if not re.search(r"蓝字|对应|红冲|正数|原发票", before):
            return m[1]
    return ""


def parse_text(text: str) -> dict:
    """按票面标签解析一页发票文字（PDF 文字层、OFD 拼出的文字都走这里）。"""
    t = _n(text).replace("\r", "")
    f: dict = {"kind": _kind(t)}
    m = _BLUE_RX.search(t)
    f["blue_no"] = m[1] if m else ""
    f["number"] = _first_number(t, r"发\s*票\s*号\s*码\s*[:：]?\s*(\d{8,20})")
    if not f["number"]:
        cands = [x for x in re.findall(r"(?<!\d)(\d{20})(?!\d)", t) if x != f["blue_no"]]
        f["number"] = cands[0] if cands else ""
    m = re.search(r"发\s*票\s*代\s*码\s*[:：]?\s*(\d{10,12})", t)
    f["code"] = m[1] if m else ""
    m = re.search(r"开\s*票\s*日\s*期\s*[:：]?\s*(20\d\d\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日|20\d\d[-/.]\d{1,2}[-/.]\d{1,2})", t)
    f["date"] = _date(m[1]) if m else _date(t)
    names = [(m.start(), m[1]) for m in re.finditer(r"名\s*称\s*[:：]\s*([^\s:：]{2,60})", t)]
    ids = [(m.start(), m[1]) for m in re.finditer(
        r"(?:统一社会信用代码\s*/\s*纳税人识别号|纳税人识别号|统一社会信用代码)\s*[:：]\s*([0-9A-Z]{15,20})", t)]
    f["buyer"] = names[0][1] if names else ""
    f["seller"] = names[1][1] if len(names) > 1 else ""
    f["buyer_tax"] = f["seller_tax"] = ""
    if len(ids) >= 2 and len(names) >= 2:      # 购买方、销售方左右并排时，两个税号先后出现
        f["buyer_tax"], f["seller_tax"] = ids[0][1], ids[1][1]
    elif ids:                                   # 只有一个税号（购买方是个人）：归给它前面最近的名称
        pos, v = ids[0]
        before = [i for i, (p, _) in enumerate(names) if p < pos]
        f["seller_tax" if before and before[-1] == 1 else "buyer_tax"] = v
    m = re.search(rf"(?<![税价])合\s*计\s*¥?\s*({_AMT})\s*¥?\s*({_AMT}|\*+)", t)
    f["amount"] = money(m[1]) if m else None
    f["tax"] = (money(m[2]) if money(m[2]) is not None else ZERO) if m else None
    m = re.search(rf"[(（]\s*小\s*写\s*[)）]\s*¥?\s*({_AMT})", t)
    f["total"] = money(m[1]) if m else None
    m = re.search(rf"[(（]\s*大\s*写\s*[)）]\s*({_CN_RUN})", t) or re.search(_CN_RUN, t)
    f["total_cn"] = re.sub(r"\s", "", m[1] if m and m.groups() else (m[0] if m else ""))
    f["items"] = _items_from_lines(t)
    m = re.search(r"备[ \t]*注[ \t]*[:：]?[ \t]*([^\n]{0,120})", t)
    f["note"] = m[1].strip() if m else ""
    f["passenger"] = f["route"] = ""
    if f["kind"] == "铁路电子客票":
        _rail(t, f)
    elif f["kind"] == "航空电子行程单":
        _air(t, f)
    if f["total"] is None and f["amount"] is not None and f["tax"] is not None:
        f["total"] = f["amount"] + f["tax"]
    f["red"] = bool(re.search(r"红字", t)) or (f["total"] is not None and f["total"] < 0)
    return f


_ID = r"\d{6,10}\*{2,8}\d{2,4}[\dX]|\d{17}[\dX]"


def _rail(t: str, f: dict):
    m = re.search(rf"票\s*价\s*[:：]?\s*¥?\s*({_AMT})", t) or re.search(rf"¥\s*({_AMT})", t)
    if m:
        f["total"] = money(m[1])
    f["amount"] = f["tax"] = None
    m = re.search(r"([一-鿿]{1,10}站)\s*(?:([GDCZTKYLS]\d{1,5}|\d{2,5})\s*)?([一-鿿]{1,10}站)", t)
    if m:
        f["route"] = f"{m[1]}→{m[3]}" + (f"（{m[2]}）" if m[2] else "")
    name = ""
    for m in re.finditer(rf"(?<![\d*])(?:{_ID})(?![\dX])[ \t]*([一-鿿·]{{2,8}})", t):
        if not re.search(r"[证号码电子客票期]", m[1]):
            name = m[1]
            break
    if not name:
        for m in re.finditer(rf"([一-鿿·]{{2,8}})[ \t]*(?<![\d*])(?:{_ID})(?![\dX])", t):
            if not re.search(r"[证号码电子客票期]", m[1]):
                name = m[1]
                break
    f["passenger"] = name
    m = re.search(r"购\s*买\s*方\s*名\s*称\s*[:：]\s*([^\s:：]{2,60})", t)
    f["buyer"] = m[1] if m else ""
    m = re.search(r"统一社会信用代码\s*[:：]\s*([0-9A-Z]{15,20})", t)
    f["buyer_tax"] = m[1] if m else ""
    f["seller"], f["seller_tax"] = "中国铁路", ""
    f["items"] = [{"name": "铁路旅客运输", "short": "运输服务", "amount": None, "rate": "", "tax": None}]


def _air(t: str, f: dict):
    m = re.search(r"旅\s*客\s*姓\s*名\s*[:：]?\s*([一-鿿·]{2,8})", t)
    f["passenger"] = m[1] if m else ""
    m = re.search(rf"(?<![税价])合\s*计\s*[:：]?\s*¥?\s*({_AMT})", t)
    if m:
        f["total"] = money(m[1])
    m = re.search(rf"增值税税额\s*[:：]?\s*¥?\s*({_AMT})", t)
    f["tax"] = money(m[1]) if m else None
    f["amount"] = None
    m = re.search(r"填\s*开\s*单\s*位\s*[:：]?\s*([^\s:：]{2,40})", t)
    if m:
        f["seller"] = m[1]
    m = re.search(r"购\s*买\s*方\s*名\s*称\s*[:：]\s*([^\s:：]{2,60})", t)
    if m:
        f["buyer"] = m[1]
    f["items"] = [{"name": "航空旅客运输", "short": "运输服务", "amount": None, "rate": "", "tax": f["tax"]}]


def _strip_ns(root):
    for el in root.iter():
        if isinstance(el.tag, str) and "}" in el.tag:
            el.tag = el.tag.split("}", 1)[1]
        if ":" in str(el.tag):
            el.tag = str(el.tag).split(":", 1)[1]
    return root


def _find(root, *names) -> str:
    low = {n.lower() for n in names}
    for el in root.iter():
        if isinstance(el.tag, str) and el.tag.lower() in low and (el.text or "").strip():
            return el.text.strip()
    return ""


def parse_xml_bytes(data: bytes) -> dict | None:
    """数电票 XML（税务局版式）和旧版电子发票的 XML。不是发票返回 None。"""
    try:
        root = _strip_ns(ET.fromstring(data))
    except ET.ParseError:
        return None
    f: dict = {}
    f["number"] = _find(root, "InvoiceNumber", "EIid", "Fphm", "InvoiceNo")
    f["code"] = _find(root, "InvoiceCode", "Fpdm")
    total = _find(root, "TotalTax-includedAmount", "TotalTaxIncludedAmount", "Jshj", "TaxInclusiveTotalAmount")
    if not (f["number"] or total):
        return None
    f["date"] = _date(_find(root, "IssueTime", "RequestTime", "Kprq", "IssueDate"))
    f["buyer"] = _find(root, "BuyerName", "GmfMc", "BuyerNm")
    f["buyer_tax"] = _find(root, "BuyerIdNum", "GmfNsrsbh", "BuyerTaxID", "BuyerTaxId")
    f["seller"] = _find(root, "SellerName", "XsfMc", "SellerNm")
    f["seller_tax"] = _find(root, "SellerIdNum", "XsfNsrsbh", "SellerTaxID", "SellerTaxId")
    f["amount"] = money(_find(root, "TotalAmWithoutTax", "Hjje", "TaxExclusiveTotalAmount"))
    f["tax"] = money(_find(root, "TotalTaxAm", "Hjse", "TaxTotalAmount"))
    f["total"] = money(total)
    f["total_cn"] = _find(root, "TotalTax-includedAmountInChinese", "TotalTaxIncludedAmountInChinese", "Jshjdx")
    f["note"] = _find(root, "Remark", "Bz", "Note")
    f["blue_no"] = _find(root, "BlueInvoiceNumber", "OriginalInvoiceNumber", "OriInvoiceNumber", "Lzfphm", "DyLzfphm",
                         "CorrespondingBlueInvoiceNo", "BlueInvoiceNo")
    items = []
    for el in root.iter():
        if not isinstance(el.tag, str) or el.tag.lower() not in ("issuiteminformation", "fpmx", "item", "invoiceitem"):
            continue
        name = _find(el, "ItemName", "Xmmc", "Name")
        if not name:
            continue
        m = re.match(r"\*([^*]+)\*", name)
        items.append({"name": name, "short": m[1] if m else "", "amount": money(_find(el, "Amount", "Je")),
                      "rate": _rate_str(_find(el, "TaxRate", "Sl")), "tax": money(_find(el, "ComTaxAm", "Se", "TaxAmount"))})
    f["items"] = items
    blob = ET.tostring(root, encoding="unicode")
    label = _find(root, "LabelName", "InvoiceType", "TypeName", "GeneralOrSpecialVAT")
    f["kind"] = _kind(label + " " + blob) or ("数电专票" if "专用" in label else "数电普票" if label or f["number"] else "发票")
    f["red"] = (f["total"] is not None and f["total"] < 0) or "红字" in label
    f["passenger"] = f["route"] = ""
    return f


# ---------------------------------------------------------------- OFD

def parse_ofd(path: Path) -> dict | None:
    try:
        z = zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        raise UserError("不是有效的 OFD 文件") from None
    with z:
        names = z.namelist()
        # 1. 版式文件里附带的原始发票 XML
        for n in names:
            low = n.lower()
            if low.endswith(".xml") and not re.search(r"(^|/)(ofd|document|content|publicres|documentres|signatures?|"
                                                       r"signedvalue|customtags?|annotations?|page_?\d*)\.xml$", low):
                f = parse_xml_bytes(z.read(n))
                if f and f.get("number") and f.get("total") is not None:
                    return f
        # 2. 页面上的文字
        objs: dict[str, str] = {}
        lines: list[tuple[int, float, float, str]] = []
        pages = sorted((n for n in names if re.search(r"Pages/Page_?\d+/Content\.xml$", n, re.I)),
                       key=lambda n: int(re.search(r"Page_?(\d+)", n, re.I)[1]))
        tpl = [n for n in names if re.search(r"Tpls/Tpl_?\d+/Content\.xml$", n, re.I)]
        for pi, n in enumerate(pages + tpl):
            try:
                root = _strip_ns(ET.fromstring(z.read(n)))
            except ET.ParseError:
                continue
            for to in root.iter("TextObject"):
                bx = [float(x) for x in (to.get("Boundary") or "0 0 0 0").split()[:4]] + [0, 0]
                txt = ""
                for tc in to.iter("TextCode"):
                    s = tc.text or ""
                    txt += s
                    try:
                        y = bx[1] + float(tc.get("Y") or 0)
                        x = bx[0] + float(tc.get("X") or 0)
                    except ValueError:
                        y, x = bx[1], bx[0]
                    if s.strip():
                        lines.append((pi, y, x, s))
                if to.get("ID"):
                    objs[to.get("ID")] = txt
        lines.sort(key=lambda r: (r[0], round(r[1] / 2.5), r[2]))
        out, last = [], None
        for pi, y, x, s in lines:
            k = (pi, round(y / 2.5))
            if last is not None and k == last:
                out[-1] += " " + s
            else:
                out.append(s)
            last = k
        f = parse_text("\n".join(out)) if out else {}
        # 3. 自定义标签（CustomTag）指向的文字，比按位置拼的准
        tagmap = {"InvoiceNo": "number", "InvoiceCode": "code", "IssueDate": "date", "BuyerName": "buyer",
                  "BuyerTaxID": "buyer_tax", "SellerName": "seller", "SellerTaxID": "seller_tax",
                  "TaxExclusiveTotalAmount": "amount", "TaxTotalAmount": "tax", "TaxInclusiveTotalAmount": "total"}
        for n in names:
            if not re.search(r"CustomTag\.xml$", n, re.I) and not re.search(r"Tags/.*\.xml$", n, re.I):
                continue
            try:
                root = _strip_ns(ET.fromstring(z.read(n)))
            except ET.ParseError:
                continue
            for el in root.iter():
                if el.tag not in tagmap:
                    continue
                refs = [r.text.strip() for r in el.iter("ObjectRef") if (r.text or "").strip()]
                val = "".join(objs.get(r, "") for r in refs).strip() or (el.text or "").strip()
                if not val:
                    continue
                key = tagmap[el.tag]
                if key in ("amount", "tax", "total"):
                    if money(val) is not None:
                        f[key] = money(val)
                elif key == "date":
                    f[key] = _date(val) or f.get("date")
                else:
                    f[key] = val
        if not f or not (f.get("number") or f.get("total") is not None):
            return None
        if f.get("total") is not None:
            f["red"] = f.get("red") or f["total"] < 0
        return f

# ---------------------------------------------------------------- PDF

def _layout_text(tp) -> str:
    """按字的位置重新拼行。真实数电票的文字层里标签和值分开存（先是一串标签，后面才是值），
    按存储顺序取出来「名称：」后面跟的不是名称；按坐标把同一高度的字拼成一行、从左到右排，才是票面的样子。"""
    try:
        n = tp.count_chars()
    except Exception:  # noqa: BLE001
        return ""
    chars = []
    for i in range(n):
        c = tp.get_text_range(i, 1)
        if not c or c.isspace():
            continue
        try:   # 用字体的框（loose），不用字形的框：小数点、「一」的字形框又扁又偏，会被拆到别的行
            l, b, r, t = tp.get_charbox(i, loose=True)
        except TypeError:
            l, b, r, t = tp.get_charbox(i)
        except Exception:  # noqa: BLE001
            continue
        h = t - b
        if h <= 0:
            continue
        chars.append(((b + t) / 2, l, r, h, c))
    if not chars:
        return ""
    chars.sort(key=lambda x: -x[0])
    lines: list[list] = []
    for ch in chars:
        cy, h = ch[0], ch[3]
        for ln in lines:      # 中心高度差不到字高一半的算同一行
            if abs(ln[0] - cy) < max(min(ln[1], h) * 0.5, 1.0):
                ln[2].append(ch)
                break
        else:
            lines.append([cy, h, [ch]])
    lines.sort(key=lambda ln: -ln[0])
    out = []
    for _, _, cs in lines:
        cs.sort(key=lambda x: x[1])
        s, last_r = "", None
        for _, l, r, h, c in cs:
            if last_r is not None and l - last_r > h * 0.35:
                s += " "
            s += c
            last_r = r
        out.append(s)
    return "\n".join(out)


def pdf_texts(path: Path) -> list[str]:
    import pypdfium2 as pdfium
    try:
        doc = pdfium.PdfDocument(str(path))
    except Exception as e:  # noqa: BLE001
        msg = str(e).lower()
        if "password" in msg or "encrypt" in msg:
            raise UserError("PDF 有密码，请先去掉密码再给我") from None
        raise UserError(f"PDF 打不开，可能文件损坏（{type(e).__name__}）") from None
    out = []
    try:
        _PDF_N[str(path)] = len(doc)
        for i in range(len(doc)):
            page = doc[i]
            tp = page.get_textpage()
            out.append(_layout_text(tp) or tp.get_text_range() or "")
            tp.close()
            page.close()
    finally:
        doc.close()
    return out


def _meaningful(s: str) -> int:
    return len(re.findall(r"[一-鿿0-9]", s or ""))


def file_md5(path: Path) -> str:
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _jpeg(im) -> tuple[bytes, str]:
    from PIL import Image
    if im.mode not in ("RGB", "L"):
        bg = Image.new("RGB", im.size, "white")
        im = im.convert("RGBA")
        bg.paste(im, mask=im.split()[-1])
        im = bg
    if max(im.size) > MAX_SIDE:
        im.thumbnail((MAX_SIDE, MAX_SIDE), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    im.convert("RGB").save(buf, "JPEG", quality=90)
    return buf.getvalue(), "image/jpeg"


def prepare(path: Path, page: int) -> tuple[bytes, str]:
    """照片转正方向、长边缩到 2048、转 JPEG；扫描版 PDF 的某一页先渲染成图片。原文件不动。"""
    if path.suffix.lower() == ".pdf":
        import pypdfium2 as pdfium
        doc = pdfium.PdfDocument(str(path))
        try:
            pg = doc[page]
            im = pg.render(scale=2).to_pil()
            pg.close()
        finally:
            doc.close()
        return _jpeg(im)
    from PIL import Image, ImageOps
    with Image.open(path) as im:
        if page:
            im.seek(page)
        im = ImageOps.exif_transpose(im)
        return _jpeg(im)


def image_frames(path: Path) -> int:
    from PIL import Image
    try:
        with Image.open(path) as im:
            return getattr(im, "n_frames", 1) if path.suffix.lower() in (".tif", ".tiff") else 1
    except Exception as e:  # noqa: BLE001
        raise UserError(f"图片打不开，可能文件损坏（{type(e).__name__}）") from None

# ---------------------------------------------------------------- 识别


OCR_PROMPT = """这是一张发票或票据的照片 / 扫描件。只输出一个 JSON 对象，不要输出别的文字，不要加代码块。字段：
{"票种": "数电专票|数电普票|增值税专用发票|增值税普通发票|铁路电子客票|航空电子行程单|出租车票|定额发票|火车票|其他",
 "发票代码": "", "发票号码": "", "开票日期": "YYYY-MM-DD",
 "购买方名称": "", "购买方税号": "", "销售方名称": "", "销售方税号": "",
 "明细": [{"项目": "票面上的项目名称，带 *分类* 的照抄", "金额": "", "税率": "", "税额": ""}],
 "金额": "合计金额（不含税）", "税额": "合计税额", "价税合计": "小写", "价税合计大写": "",
 "乘车人": "", "行程": "出发站→到达站", "备注": "", "红字": false, "对应蓝字发票号码": ""}
票面上没有或看不清的字段填空字符串，不要猜，不要补算。金额只写数字，负数带负号。
如果图片不是发票或票据，只输出 {"不是发票": true}。"""


def ocr_image(data: bytes, mime: str, key: str) -> dict:
    """调识别服务认一张票，返回票面字段（字典）。测试里会替换成假的。"""
    import base64
    payload = {"model": MODEL, "max_tokens": 4096, "temperature": 0, "messages": [{"role": "user", "content": [
        {"type": "image_url", "image_url": {"url": f"data:{mime};base64," + base64.b64encode(data).decode()}},
        {"type": "text", "text": OCR_PROMPT}]}]}
    err: Exception | None = None
    for wait in (0, 3, 10):
        if wait:
            time.sleep(wait)
        try:
            r = zy_spend._post("/chat/completions", payload, key, 180)
            text = (((r.get("choices") or [{}])[0].get("message") or {}).get("content") or "")
            if isinstance(text, list):
                text = "".join(x.get("text", "") for x in text if isinstance(x, dict))
            m = re.search(r"\{.*\}", text, re.S)
            if not m:
                raise ValueError("识别结果不是 JSON")
            return json.loads(m[0])
        except zy_spend.SpendError as e:
            err = e
            if re.search(r"401|余额|413|429", str(e)):
                break
        except ValueError as e:
            err = e
    raise RuntimeError(str(err) if err else "识别失败")


def ocr_fields(d: dict) -> dict | None:
    if not isinstance(d, dict) or d.get("不是发票"):
        return None
    g = lambda k: _n(d.get(k) or "").strip()  # noqa: E731
    items = []
    for it in d.get("明细") or []:
        if not isinstance(it, dict):
            continue
        name = _n(it.get("项目") or "").strip()
        m = re.match(r"\*([^*]+)\*", name)
        items.append({"name": name, "short": m[1] if m else "", "amount": money(it.get("金额")),
                      "rate": _rate_str(it.get("税率")), "tax": money(it.get("税额"))})
    kind = g("票种")
    f = {"kind": "" if kind == "其他" else kind, "code": re.sub(r"\D", "", g("发票代码")),
         "number": re.sub(r"\D", "", g("发票号码")), "date": _date(g("开票日期")),
         "buyer": g("购买方名称"), "buyer_tax": g("购买方税号").upper(), "seller": g("销售方名称"),
         "seller_tax": g("销售方税号").upper(), "items": items, "amount": money(d.get("金额")), "tax": money(d.get("税额")),
         "total": money(d.get("价税合计")), "total_cn": g("价税合计大写"), "note": g("备注"),
         "passenger": g("乘车人"), "route": g("行程"), "blue_no": re.sub(r"\D", "", g("对应蓝字发票号码"))}
    if kind in ("铁路电子客票", "火车票") and not f["seller"]:
        f["seller"] = "中国铁路"
    if f["total"] is None and f["amount"] is not None and f["tax"] is not None:
        f["total"] = f["amount"] + f["tax"]
    f["red"] = d.get("红字") is True or (f["total"] is not None and f["total"] < 0)
    if not (f["number"] or f["total"] is not None):
        return None
    return f

# ---------------------------------------------------------------- 读文件


def make_inv(src: Path, fm: str, pages: list, f: dict) -> Inv:
    inv = Inv(src=src, fmt=fm, pages=list(pages))
    for k in ("kind", "code", "number", "date", "buyer", "buyer_tax", "seller", "seller_tax", "items", "amount", "tax",
              "total", "total_cn", "note", "red", "blue_no", "passenger", "route"):
        if k in f and f[k] is not None:
            setattr(inv, k, f[k])
    inv.buyer, inv.seller = _n(inv.buyer).strip(), _n(inv.seller).strip()
    inv.ocr = fm == "识别"
    if not inv.kind:
        inv.kind = "发票"
    return inv


def collect(paths, out_dir: Path):
    """返回（文件列表，没读的 [(文件, 原因)]）。文件夹往下找，跳过输出文件夹和报销包。"""
    files, skipped, seen = [], [], set()
    out_r = out_dir.resolve()

    def add(p: Path):
        r = p.resolve()
        if r in seen or out_r in r.parents or r == out_r or p.name.startswith((".", "~$")):
            return
        if any(part == PACK for part in p.parts):
            return
        seen.add(r)
        ext = p.suffix.lower()
        if ext in INV_EXT or ext in IMG_EXT:
            files.append(p)
        else:
            skipped.append((p, NO_EXT.get(ext, "认不出是什么文件，跳过")))

    for a in paths:
        p = Path(a).expanduser()
        if p.is_dir():
            for q in sorted(p.rglob("*")):
                if q.is_file():
                    add(q)
        elif p.is_file():
            add(p)
        else:
            skipped.append((p, "找不到这个文件"))
    return files, skipped


def read_local(files) -> tuple[list[Inv], list[dict], list, dict]:
    """本机能读的直接读；要识别的列成计划。返回（发票，识别计划，没读的，每个文件认成什么）。"""
    invs, plan, bad, info = [], [], [], {}
    for p in files:
        ext = p.suffix.lower()
        try:
            if ext == ".xml":
                f = parse_xml_bytes(p.read_bytes())
                if not f:
                    bad.append((p, "这个 XML 不像发票"))
                    continue
                invs.append(make_inv(p, "xml", [], f))
                info[p] = ("数电票 XML", 1)
            elif ext == ".ofd":
                f = parse_ofd(p)
                if not f:
                    bad.append((p, "OFD 里没读到发票号码和金额，请改用同一张票的 PDF 或 XML"))
                    continue
                invs.append(make_inv(p, "ofd", [], f))
                info[p] = ("OFD", 1)
            elif ext == ".pdf":
                texts = pdf_texts(p)
                n0, scanned, cur = len(invs), 0, None
                for i, t in enumerate(texts):
                    if _meaningful(t) < 20:
                        plan.append({"src": p, "page": i, "key": f"{file_md5(p)}:{i}"})
                        scanned += 1
                        cur = None
                        continue
                    f = parse_text(t)
                    if not (f["number"] or f["total"] is not None):
                        if cur is not None:
                            cur.pages.append(i)   # 发票明细很多时的续页
                        continue
                    if cur is not None and f["number"] and f["number"] == cur.number:
                        cur.pages.append(i)
                        for k in ("amount", "tax", "total", "total_cn"):
                            if getattr(cur, k) in (None, "") and f.get(k) not in (None, ""):
                                setattr(cur, k, f[k])
                        cur.items += f["items"]
                        continue
                    cur = make_inv(p, "pdf", [i], f)
                    invs.append(cur)
                got = len(invs) - n0
                if not got and not scanned:
                    bad.append((p, "PDF 里没读到发票号码和金额，不像发票"))
                    continue
                info[p] = ("PDF" + (f"，{scanned} 页是扫描的要识别" if scanned else ""), got)
            else:
                n = image_frames(p)
                md5 = file_md5(p)
                for i in range(n):
                    plan.append({"src": p, "page": i, "key": f"{md5}:{i}"})
                info[p] = ("图片，要识别", 0)
        except UserError as e:
            bad.append((p, str(e)))
        except Exception as e:  # noqa: BLE001
            bad.append((p, f"读的时候出错（{type(e).__name__}），请换成同一张票的另一种格式"))
    return invs, plan, bad, info


def run_ocr(plan, out: Path, confirm: bool, no_ocr: bool):
    """返回（识别出的发票，识别失败的 [(文件, 原因)]，状态）。状态 stop 表示要先确认费用。"""
    done: dict = {}
    pf = out / PROGRESS
    if pf.exists():
        try:
            done = json.loads(pf.read_text(encoding="utf-8"))
        except ValueError:
            done = {}
    todo = [p for p in plan if p["key"] not in done]
    failed: list = []
    if plan:
        print(f"有 {len(plan)} 张是照片或扫描件，要用识别服务认" + (f"（其中 {len(plan) - len(todo)} 张识别过，不再扣费）"
                                                     if len(todo) < len(plan) else "") + "。")
    if todo and no_ocr:
        print("加了 --no-ocr，这几张先不识别，列在汇总的「没读的文件」里。")
        failed = [(p["src"], "照片或扫描件，没识别（加了 --no-ocr）") for p in todo]
        todo = []
    key = None
    if todo:
        key = zy_spend.resolve_key()
        if not key:
            print("找不到模型服务的密钥，照片和扫描件先不识别。设置环境变量 ZHIYAN_API_KEY 后原命令再跑一次。")
            failed = [(p["src"], "照片或扫描件，没找到密钥，没识别") for p in todo]
            todo = []
    if todo:
        n = len(todo)
        print(f"预计费用：{n} 张 × 约 ¥{PRICE_LO:.2f}～¥{PRICE_HI:.2f} = 约 ¥{n * PRICE_LO:.2f}～¥{n * PRICE_HI:.2f}"
              "（从余额扣，按图片大小略有不同）")
        print("照片会上传到识别服务，涉密的票据请不要识别（可以加 --no-ocr 跳过）。")
        before = zhiyan_cost.account(zy_spend.BASE_URL, key)
        if not zhiyan_cost.check(n * PRICE_HI, confirm, before):
            return [], [], "stop"
        out.mkdir(parents=True, exist_ok=True)
        print(f"开始识别，每张约 10～30 秒，同时识别 {WORKERS} 张：")

        def work(p):
            return p, ocr_image(*prepare(p["src"], p["page"]), key)

        k = 0
        with ThreadPoolExecutor(WORKERS) as ex:
            futs = {ex.submit(work, p): p for p in todo}
            for fu in as_completed(futs):
                k += 1
                p = futs[fu]
                try:
                    _, d = fu.result()
                except Exception as e:  # noqa: BLE001
                    failed.append((p["src"], f"识别失败：{e}"))
                    print(f"  [{k}/{n}] ✗ {e}")
                    continue
                done[p["key"]] = d
                pf.write_text(json.dumps(done, ensure_ascii=False, indent=1), encoding="utf-8")
                print(f"  [{k}/{n}] ✓")
        cost = zhiyan_cost.spent(zy_spend.BASE_URL, key, before, expect=len(failed) < n)
        if cost is not None and cost >= 0.005:
            print(f"这次识别实际花费约 {zhiyan_cost.money(cost)}。")
        elif cost is not None and len(failed) < n:
            print("这次识别实际花费不到 ¥0.01（记账有几秒延迟，准确数字在控制台的使用日志里看）。")
        if failed:
            print(f"有 {len(failed)} 张识别失败，没扣费的不用管；原命令再跑一次只补这几张，识别好的不重复扣费。")
    invs = []
    for p in plan:
        if p["key"] not in done:
            continue
        f = ocr_fields(done[p["key"]])
        if not f:
            failed.append((p["src"], "识别后看不像发票"))
            continue
        invs.append(make_inv(p["src"], "识别", [p["page"]], f))
    return invs, failed, "ok"

# ---------------------------------------------------------------- 核对、去重、红冲

RANK = {"xml": 0, "ofd": 1, "pdf": 2, "识别": 3}


def check_amounts(inv: Inv):
    if inv.total is None:
        inv.issue("缺信息", "没读到价税合计，不计入合计，请对照原票核对")
        inv.counted = "否（没读到金额）"
        return
    if inv.amount is not None and inv.tax is not None and abs(inv.amount + inv.tax - inv.total) > CENT:
        inv.issue("金额对不上", f"金额 {fmt(inv.amount)} + 税额 {fmt(inv.tax)} ≠ 价税合计 {fmt(inv.total)}，请对照原票核对")
    if inv.total_cn:
        cn = cn_money(inv.total_cn)
        if cn is None:
            inv.issue("金额对不上", "大写金额没读懂，请对照原票核对")
        elif abs(cn) != abs(inv.total):
            inv.issue("金额对不上", f"大写 {inv.total_cn}（{fmt(cn)}）和小写 {fmt(inv.total)} 不一致，请对照原票核对")
    amts = [i["amount"] for i in inv.items if i.get("amount") is not None]
    if inv.amount is not None and amts and len(amts) == len(inv.items) and abs(sum(amts) - inv.amount) > CENT:
        inv.issue("金额对不上", f"明细金额加起来 {fmt(sum(amts))}，和合计金额 {fmt(inv.amount)} 不一致，请对照原票核对")
    if not inv.number:
        inv.issue("缺信息", "没读到发票号码，请对照原票核对")
    if not inv.date:
        inv.issue("缺信息", "没读到开票日期，请对照原票核对")
    if inv.ocr:
        inv.issue("识别得到", "照片或扫描件识别出来的，金额、号码请对照原票核对")


def dedupe(invs: list[Inv]) -> int:
    """同一张票的几份文件只算一次。返回多出来的文件数。"""
    groups: dict[str, list[Inv]] = defaultdict(list)
    for v in invs:
        if v.key():
            groups[v.key()].append(v)
    extra = 0
    for g in groups.values():
        if len(g) < 2:
            continue
        g.sort(key=lambda v: (RANK.get(v.fmt, 9), str(v.src)))
        keep = g[0]
        for v in g[1:]:
            extra += 1
            v.counted, v.dup_of = "否（同一张票的另一份文件）", keep
            keep.copies.append(v)
            for k in ("date", "buyer", "seller", "amount", "tax", "total", "passenger", "route"):
                if getattr(keep, k) in (None, "") and getattr(v, k) not in (None, ""):
                    setattr(keep, k, getattr(v, k))
            if v.total is not None and keep.total is not None and v.total != keep.total:
                keep.issue("几份文件不一致", f"同一张票的几份文件金额不一样（{fmt(keep.total)} / {fmt(v.total)}），请对照原票核对")
        if all(v.ocr for v in g):
            continue
        keep.issues = [x for x in keep.issues if x[0] != "识别得到"]
        keep.ocr = keep.fmt == "识别"
    return extra


def _skey(s: str) -> str:
    return re.sub(r"[\s()（）]|有限责任公司|股份有限公司|有限公司|分公司|公司", "", _n(s))


def suspect_dups(invs: list[Inv]):
    g: dict[tuple, list[Inv]] = defaultdict(list)
    for v in invs:
        if v.counted == "是" and v.total is not None and v.date and v.kind not in ("定额发票", "出租车票"):
            g[(_skey(v.seller), v.total, v.date)].append(v)
    for vs in g.values():
        if len(vs) < 2:
            continue
        if len({v.passenger for v in vs}) > 1 or len({v.route for v in vs}) > 1:
            continue
        for v in vs:
            v.issue("疑似重复", f"同一天、同一销售方、同样金额的票有 {len(vs)} 张（号码不同），请核对是不是重复")


def match_red(invs: list[Inv]) -> tuple[int, int]:
    """红字发票冲抵对应的蓝字发票。返回（冲掉的对数，没找到蓝字的红字张数）。"""
    by_no = {v.number: v for v in invs if v.number and not v.red and v.counted == "是"}
    pairs = orphan = 0
    for r in invs:
        if not r.red or r.counted != "是":
            continue
        b = by_no.get(r.blue_no) if r.blue_no else None
        if b is None and r.blue_no:
            b = next((v for n, v in by_no.items() if n.endswith(r.blue_no) or r.blue_no.endswith(n)), None)
        if b is None:
            orphan += 1
            r.counted = "否（红字发票，没找到对应的蓝字发票）"
            r.issue("红冲", "红字发票，这批里没有它冲的那张蓝字发票，不计入；蓝字发票如果已经报过，请告诉财务")
            continue
        if r.total is not None and b.total is not None and r.total + b.total == 0:
            pairs += 1
            r.counted = b.counted = "否（已红冲）"
            b.issue("红冲", f"这张已被红字发票（号码后 6 位 {r.number[-6:]}）全额冲掉，不计入")
            r.issue("红冲", f"红字发票，全额冲掉了号码后 6 位 {b.number[-6:]} 的蓝字发票，两张都不计入")
        else:
            pairs += 1
            b.issue("红冲", f"这张被红字发票部分冲掉（{fmt(r.total or 0)}），两张都计入，请核对")
            r.issue("红冲", f"红字发票，部分冲掉号码后 6 位 {b.number[-6:]} 的蓝字发票，两张都计入，请核对")
    return pairs, orphan

# ---------------------------------------------------------------- 分类

CATS = ["餐饮", "住宿", "交通", "办公用品", "通讯", "培训会议", "快递物流", "软件和云服务", "其他"]
# 数电票项目名称里 *简称* 是税收分类简称，最准
SHORT = [("餐饮", r"餐饮"), ("住宿", r"住宿"),
         ("交通", r"运输服务|客运|旅客运输|铁路|航空|出租|公路|水路|公共交通|通行费|停车|过路|过桥|成品油|汽油|柴油|代驾|车辆租赁|汽车租赁"),
         ("通讯", r"电信|通信|通讯"),
         ("快递物流", r"收派|快递|物流|邮政|仓储|装卸"),
         ("软件和云服务", r"信息技术|软件|信息系统|云服务|数据处理|互联网|电子计算机网络|信息服务"),
         ("培训会议", r"教育|培训|会议|会展|展览"),
         ("办公用品", r"纸制品|文具|办公|计算机|打印|复印|墨盒|硒鼓|印刷|日用杂品|家具")]
KEYWORD = [("餐饮", r"餐|饭|酒楼|食府|面馆|火锅|烧烤|咖啡|瑞幸|星巴克|麦当劳|肯德基|饿了么|美团外卖|茶饮|食品|饮品"),
           ("住宿", r"酒店|宾馆|旅馆|民宿|客栈|公寓|汉庭|如家|锦江|华住|亚朵|携程|途家"),
           ("交通", r"滴滴|出行|出租|高德|曹操|首汽|T3|铁路|12306|航空|机场|加油|石化|石油|停车|地铁|公交|高速|ETC"),
           ("通讯", r"移动|联通|电信|广电"),
           ("快递物流", r"顺丰|快递|圆通|中通|申通|韵达|极兔|德邦|物流|EMS"),
           ("软件和云服务", r"阿里云|腾讯云|华为云|百度智能云|火山引擎|云计算|软件|域名|服务器"),
           ("办公用品", r"文具|得力|晨光|办公|京东|打印"),
           ("培训会议", r"培训|教育|会议|学院|考试")]


def load_unit(path: str | None) -> dict:
    if not path:
        return {}
    p = Path(path).expanduser()
    try:
        d = json.loads(p.read_text(encoding="utf-8-sig"))
    except FileNotFoundError:
        raise UserError(f"找不到单位规则文件 {p}") from None
    except ValueError as e:
        raise UserError(f"单位规则文件不是合法的 JSON：{e}") from None
    if not isinstance(d, dict):
        raise UserError("单位规则文件要写成 {\"抬头\": ..., \"税号\": ...} 这样的对象，见 references/报销规则.md")
    return d


def categorize(inv: Inv, unit: dict):
    text = " ".join([inv.seller, inv.item_text(), inv.kind])
    for kw, cat in (unit.get("分类") or {}).items():
        if kw and kw.lower() in text.lower():
            inv.cat, inv.cat_from = cat, "单位规则"
            return
    if inv.kind in ("铁路电子客票", "航空电子行程单", "出租车票", "火车票"):
        inv.cat, inv.cat_from = "交通", "票种"
        return
    shorts = " ".join(i.get("short") or "" for i in inv.items)
    if shorts.strip():
        for cat, rx in SHORT:
            if re.search(rx, shorts):
                inv.cat, inv.cat_from = cat, "税收分类简称"
                return
    for cat, rx in KEYWORD:
        if re.search(rx, text, re.I):
            inv.cat, inv.cat_from = cat, "关键词"
            return
    inv.cat, inv.cat_from = "其他", ""


def _same_name(a: str, b: str) -> bool:
    return re.sub(r"[\s()（）]", "", _n(a)) == re.sub(r"[\s()（）]", "", _n(b))


_ORG = re.compile(r"公司|集团|银行|医院|学校|大学|学院|政府|局|委员会|中心|研究|事务所|协会|学会|工作室|商行|店|厂|部|处|社|院|所|站|队|"
                  r"馆|铁路|航空|个体|经营|餐|酒|业|科技|服务|网络")


def looks_person(name: str) -> bool:
    n = _n(name).strip()
    if not n or _ORG.search(n):
        return False
    return bool(re.fullmatch(r"[一-鿿·]{2,5}", n)) and n[0] in zp._SURNAMES


def find_issues(invs: list[Inv], unit: dict, within: int, today: _dt.date):
    title, taxno = _n(unit.get("抬头") or "").strip(), _n(unit.get("税号") or "").strip().upper()
    days = int(unit.get("几天内") or within or 0)
    caps = unit.get("每张上限") or {}
    for v in invs:
        if v.counted.startswith("否（同一张票"):
            continue
        is_ticket = v.kind in ("铁路电子客票", "航空电子行程单", "出租车票", "定额发票", "火车票")
        if v.buyer in ("个人", "个人（个人）") or looks_person(v.buyer):
            v.issue("个人抬头", "购买方是个人，请核对单位是不是要求开单位抬头")
        elif title and v.buyer and not _same_name(v.buyer, title):
            v.issue("抬头不一致", f"购买方「{v.buyer}」和单位抬头「{title}」不一致，请核对")
        elif title and not v.buyer and not is_ticket:
            v.issue("抬头不一致", "没读到购买方名称，请对照原票核对抬头")
        if taxno and v.buyer_tax and v.buyer_tax.upper() != taxno and not looks_person(v.buyer):
            v.issue("税号不一致", "购买方税号和单位税号不一致，请核对")
        if days and v.date and (today - v.date).days > days:
            v.issue("开票时间久", f"开票日期 {v.date} 离今天超过 {days} 天，请核对单位的报销时限")
        if v.date and v.date > today:
            v.issue("缺信息", f"开票日期 {v.date} 在今天之后，请对照原票核对")
        cap = money(caps.get(v.cat)) if v.cat in caps else None
        if cap is not None and v.total is not None and v.total > cap:
            v.issue("超过上限", f"{v.cat}每张上限 {fmt(cap)} 元，这张 {fmt(v.total)} 元，请核对")
        if v.cat == "其他" and v.counted == "是":
            v.issue("没认出类别", "没认出是哪一类，可以在单位规则文件的「分类」里补关键词")
    tcap = unit.get("每类合计上限") or {}
    sums: dict[str, Decimal] = defaultdict(lambda: ZERO)
    for v in invs:
        if v.counted == "是" and v.total is not None:
            sums[v.cat] += v.total
    for cat, cap in tcap.items():
        c = money(cap)
        if c is not None and sums.get(cat, ZERO) > c:
            for v in invs:
                if v.counted == "是" and v.cat == cat:
                    v.issue("超过上限", f"{cat}合计 {fmt(sums[cat])} 元，超过单位规定的 {fmt(c)} 元，请核对")

# ---------------------------------------------------------------- 打码


class Coder:
    def __init__(self, path: Path):
        self.path = path
        self.map: dict[str, str] = {}
        if path.exists():
            try:
                self.map = json.loads(path.read_text(encoding="utf-8-sig"))
            except ValueError:
                self.map = {}
        self.rev = {v: k for k, v in self.map.items()}
        nums = [int(m[1]) for k in self.map if (m := re.fullmatch(r"〔个人(\d+)〕", k))]
        self.next = max(nums, default=0) + 1

    def code(self, name: str) -> str:
        if name not in self.rev:
            c = f"〔个人{self.next}〕"
            self.next += 1
            self.map[c], self.rev[name] = name, c
        return self.rev[name]

    def save(self):
        self.path.write_text(json.dumps(self.map, ensure_ascii=False, indent=1), encoding="utf-8")


def shown_src(name: str) -> str:
    out = name
    for f in sorted(zp.detect(name), key=lambda f: -f.start):
        if f.tier != "suspect" and f.kind in ("手机", "电话", "银行卡", "身份证", "邮箱"):
            out = out[:f.start] + zp.mask(f.value, f.kind) + out[f.end:]
    return re.sub(r"\d{11,}", lambda m: m[0][:2] + "****" + m[0][-4:], out)


def apply_privacy(invs: list[Inv], coder: Coder):
    alias: dict[str, str] = {}
    for v in invs:
        for attr in ("buyer", "seller", "passenger"):
            name = getattr(v, attr)
            if name and (attr == "passenger" or looks_person(name)):
                alias.setdefault(name, coder.code(name))
    keys = sorted((x for x in alias if len(x) >= 2), key=len, reverse=True)
    rx = re.compile("|".join(re.escape(x) for x in keys)) if keys else None

    def sub(s: str) -> str:
        s = _n(s)
        return rx.sub(lambda m: alias[m[0]], s) if rx else s
    for v in invs:
        v.shown_buyer = alias.get(v.buyer) or ("个人" if v.buyer.startswith("个人") else _mask(v.buyer))
        v.shown_seller = alias.get(v.seller) or _mask(v.seller)
        item = v.item_text() + (f"（乘车人 {alias.get(v.passenger, '')}）" if v.passenger else "")
        v.shown_item = _mask(sub(item))
        v.shown_note = _mask(sub(v.note))
        v.shown_src = shown_src(sub(v.src_name()))


def tail6(no: str) -> str:
    return "…" + no[-6:] if no else "-"

# ---------------------------------------------------------------- 输出

DETAIL_HEAD = ["序号", "开票日期", "票种", "号码后6位", "销售方", "购买方", "类别", "项目", "金额", "税额", "价税合计", "是否计入",
               "来源文件", "格式", "要核对", "备注"]
ISSUE_ORDER = ["金额对不上", "识别得到", "几份文件不一致", "疑似重复", "红冲", "抬头不一致", "税号不一致", "个人抬头", "开票时间久",
               "超过上限", "缺信息", "没认出类别"]
ISSUE_TITLE = {"金额对不上": "金额对不上", "识别得到": "照片、扫描件识别得到的", "几份文件不一致": "同一张票几份文件不一致",
               "疑似重复": "疑似重复", "红冲": "红字发票、被红冲的", "抬头不一致": "抬头不一致", "税号不一致": "税号不一致",
               "个人抬头": "个人抬头", "开票时间久": "开票时间较久", "超过上限": "超过单位上限", "缺信息": "缺信息",
               "没认出类别": "没认出类别"}


def _f(x) -> str:
    return fmt(x) if x is not None else ""


def _issue_text(v: Inv) -> str:
    return "；".join(t for _, t in v.issues)


def write_detail(path: Path, invs: list[Inv]):
    with path.open("w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(DETAIL_HEAD)
        for v in invs:
            w.writerow([v.seq or "-", v.date or "", v.kind, tail6(v.number), v.shown_seller, v.shown_buyer, v.cat,
                        _cut(v.shown_item, 60), _f(v.amount), _f(v.tax), _f(v.total), v.counted, v.shown_src, v.fmt,
                        _cut(_mask(_issue_text(v)), 200), _cut(v.shown_note, 60)])


def _fname(s: str, n: int = 20) -> str:
    s = re.sub(r'[\\/:*?"<>|\s]+', "", _n(s))
    return s[:n] or "未知"


def write_pack(out: Path, counted: list[Inv], coder: Coder) -> tuple[int, list[str]]:
    """按序号复制发票到报销包；PDF 一份有几张票的，抽出那几页。原文件不动。"""
    pack = out / PACK
    pack.mkdir(parents=True, exist_ok=True)
    for old in pack.iterdir():
        if old.is_file() and re.match(r"^\d{2,3}_", old.name):
            old.unlink()
    n, notes = 0, []
    width = 3 if len(counted) >= 100 else 2
    for v in counted:
        seller = coder.rev.get(v.seller) if looks_person(v.seller) else v.seller
        base = f"{v.seq:0{width}d}_{v.date or '无日期'}_{_fname(seller)}_{fmt(v.total or 0).replace(',', '')}"
        done_ext = set()
        for c in [v] + v.copies:
            ext = c.src.suffix.lower()
            if ext in done_ext:
                continue
            done_ext.add(ext)
            dst = pack / (base + ext)
            try:
                if ext == ".pdf" and c.pages and _pdf_count(c.src) > len(c.pages):
                    from pypdf import PdfReader, PdfWriter
                    r, w = PdfReader(str(c.src)), PdfWriter()
                    for i in c.pages:
                        w.add_page(r.pages[i])
                    with dst.open("wb") as fh:
                        w.write(fh)
                else:
                    shutil.copy2(c.src, dst)
                n += 1
            except Exception as e:  # noqa: BLE001
                notes.append(f"序号 {v.seq} 复制失败（{type(e).__name__}）")
    return n, notes


def write_merged(path: Path, counted: list[Inv]) -> tuple[int, list[int]]:
    """所有发票按序号合成一份 PDF；照片转成 PDF 页。只有 OFD、XML 的放不进来，返回它们的序号。"""
    from pypdf import PdfReader, PdfWriter
    w, missing = PdfWriter(), []
    for v in counted:
        cands = sorted([v] + v.copies, key=lambda c: {".pdf": 0}.get(c.src.suffix.lower(), 1 if c.src.suffix.lower() in IMG_EXT else 2))
        c = cands[0]
        ext = c.src.suffix.lower()
        try:
            if ext == ".pdf":
                r = PdfReader(str(c.src))
                for i in (c.pages or range(len(r.pages))):
                    w.add_page(r.pages[i])
            elif ext in IMG_EXT:
                from PIL import Image, ImageOps
                with Image.open(c.src) as im:
                    if c.pages and c.pages[0]:
                        im.seek(c.pages[0])
                    im = ImageOps.exif_transpose(im).convert("RGB")
                    if max(im.size) > MAX_SIDE:
                        im.thumbnail((MAX_SIDE, MAX_SIDE))
                    buf = io.BytesIO()
                    im.save(buf, "PDF", resolution=200)
                buf.seek(0)
                for pg in PdfReader(buf).pages:
                    w.add_page(pg)
            else:
                missing.append(v.seq)
        except Exception:  # noqa: BLE001
            missing.append(v.seq)
    if len(w.pages):
        with path.open("wb") as fh:
            w.write(fh)
    return len(w.pages), missing


def write_xlsx(path: Path, counted: list[Inv], others: list[Inv]):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    head = ["序号", "开票日期", "票种", "发票代码", "发票号码", "销售方", "销售方税号", "购买方", "购买方税号", "类别", "项目",
            "金额", "税额", "价税合计", "来源文件", "要核对", "备注"]
    widths = [6, 12, 16, 14, 24, 30, 22, 30, 22, 12, 40, 12, 10, 12, 36, 50, 30]
    wb = Workbook()
    bold, fill = Font(bold=True), PatternFill("solid", fgColor="E8F0E8")

    def sheet(ws, rows: list[Inv], totals: bool):
        ws.append(head)
        for c in ws[1]:
            c.font, c.fill = bold, fill
        for v in rows:
            ws.append([v.seq or "", v.date.isoformat() if v.date else "", v.kind, v.code, v.number, v.seller, v.seller_tax,
                       v.buyer, v.buyer_tax, v.cat, v.item_text() + (f"（乘车人 {v.passenger}）" if v.passenger else ""),
                       float(v.amount) if v.amount is not None else None, float(v.tax) if v.tax is not None else None,
                       float(v.total) if v.total is not None else None, v.src_name(), _issue_text(v) or "",
                       (v.counted + "；" if v.counted != "是" else "") + v.note])
        if totals and rows:
            ws.append([])
            by: dict[str, list] = defaultdict(lambda: [0, ZERO, ZERO, ZERO])
            for v in rows:
                b = by[v.cat]
                b[0] += 1
                b[1] += v.amount or ZERO
                b[2] += v.tax or ZERO
                b[3] += v.total or ZERO
            for cat in sorted(by, key=lambda c: CATS.index(c) if c in CATS else 99):
                b = by[cat]
                ws.append(["", "", "", "", "", "", "", "", "", cat, f"小计 {b[0]} 张", float(b[1]), float(b[2]), float(b[3])])
            tot = [sum((x[i] for x in by.values()), ZERO) for i in (1, 2, 3)]
            ws.append(["", "", "", "", "", "", "", "", "", "总计", f"共 {len(rows)} 张", *(float(x) for x in tot)])
            for c in ws[ws.max_row]:
                c.font = bold
        for i, wd in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = wd
        for row in ws.iter_rows(min_row=2):
            for c in row[11:14]:
                c.number_format = "#,##0.00"
            for c in (row[10], row[15], row[16]):
                c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.freeze_panes = "A2"

    ws = wb.active
    ws.title = "报销明细"
    sheet(ws, counted, True)
    if others:
        sheet(wb.create_sheet("没计入的"), others, False)
    wb.save(str(path))


def summary_md(out: Path, files_info, bad, invs, counted, extra, pairs, orphan, ocr_failed, pack_n, merged, today,
               unit: dict) -> str:
    L = ["# 发票整理汇总", "",
         "本文件由 receipt_tool.py 生成，金额都是脚本算的；个人名字换成〔个人N〕，发票号码只留后 6 位，税号不写进来。", "",
         f"整理日期：{today}" + (f"；单位抬头：{_mask(unit['抬头'])}" if unit.get("抬头") else "；没给单位规则（不核对抬头、上限）"), "",
         "## 读了哪些文件", ""]
    rows = [[shown_src(p.name), what, n] for p, (what, n) in files_info.items()]
    L += [_table(["文件", "认成", "读出几张票"], rows[:60]) if rows else "没有能读的发票文件。"]
    if len(rows) > 60:
        L.append(f"（共 {len(rows)} 个文件，只列前 60 个）")
    skipped = list(bad) + list(ocr_failed)
    if skipped:
        L += ["", "没读的文件：", ""]
        L += [f"- {shown_src(p.name)}：{why}" for p, why in skipped[:40]]
    L += ["", "## 去重和红冲", "",
          f"- 同一张票有几份文件的（例如下了 PDF 又拍了照）：多出 {extra} 份文件，只算一次",
          f"- 红字发票冲蓝字发票：{pairs} 对",
          f"- 没找到对应蓝字发票的红字发票：{orphan} 张，不计入"]
    amt = sum((v.amount or ZERO for v in counted), ZERO)
    tax = sum((v.tax or ZERO for v in counted), ZERO)
    tot = sum((v.total or ZERO for v in counted), ZERO)
    no_split = sum(1 for v in counted if v.amount is None)
    L += ["", "## 合计", "", _table(["项目", "数"], [["计入的发票", f"{len(counted)} 张"], ["金额（不含税，元）", fmt(amt)],
                                                   ["税额（元）", fmt(tax)], ["价税合计（元）", fmt(tot)]])]
    if no_split:
        L.append(f"\n其中 {no_split} 张（铁路客票、行程单、出租车票等）票面只有合计，没有拆金额和税额，只算进价税合计。")
    by: dict[str, list] = defaultdict(lambda: [0, ZERO, ZERO, ZERO])
    for v in counted:
        b = by[v.cat]
        b[0] += 1
        b[1] += v.amount or ZERO
        b[2] += v.tax or ZERO
        b[3] += v.total or ZERO
    if counted:
        L += ["", "## 按类别", "", _table(["类别", "张数", "金额（元）", "税额（元）", "价税合计（元）", "占合计"], [
            [c, by[c][0], fmt(by[c][1]), fmt(by[c][2]), fmt(by[c][3]), f"{by[c][3] / tot * 100:.1f}%" if tot else "-"]
            for c in sorted(by, key=lambda c: -by[c][3])])]
        bm: dict[str, list] = defaultdict(lambda: [0, ZERO])
        for v in counted:
            k = v.date.strftime("%Y-%m") if v.date else "没读到日期"
            bm[k][0] += 1
            bm[k][1] += v.total or ZERO
        L += ["", "## 按月（开票日期）", "", _table(["月份", "张数", "价税合计（元）"],
                                               [[k, bm[k][0], fmt(bm[k][1])] for k in sorted(bm)])]
    flagged = [v for v in invs if v.issues and not v.counted.startswith("否（同一张票")]
    L += ["", f"## 要核对的（{len(flagged)} 张）", ""]
    if not flagged:
        L.append("没有。")
    for kind in ISSUE_ORDER:
        vs = [v for v in flagged if any(k == kind for k, _ in v.issues)]
        if not vs:
            continue
        L += [f"### {ISSUE_TITLE[kind]}（{len(vs)} 张）", ""]
        L.append(_table(["序号", "开票日期", "号码后6位", "销售方", "价税合计", "说明"], [
            [v.seq or "-", v.date or "", tail6(v.number), _cut(v.shown_seller, 24), _f(v.total),
             _cut(_mask("；".join(t for k, t in v.issues if k == kind)), 90)] for v in vs[:30]]))
        if len(vs) > 30:
            L.append(f"（共 {len(vs)} 张，只列前 30 张；其余用 find 查）")
        L.append("")
    L += ["这里只核对票面信息，发票真伪查不了，可以到全国增值税发票查验平台（inv-veri.chinatax.gov.cn）自己查；"
          "能不能报、按什么标准报，以单位财务规定为准。", "",
          "## 发票清单" + ("（前 60 张）" if len(counted) > 60 else ""), ""]
    if counted:
        L.append(_table(["序号", "开票日期", "票种", "号码后6位", "销售方", "类别", "项目", "价税合计", "要核对"], [
            [v.seq, v.date or "", v.kind, tail6(v.number), _cut(v.shown_seller, 24), v.cat, _cut(v.shown_item, 30),
             _f(v.total), "是" if v.issues else ""] for v in counted[:60]]))
    else:
        L.append("没有计入的发票。")
    L += ["", "## 文件", "",
          f"- {XLSX}：完整信息（完整发票号码、税号、真名），给用户本人交财务用，AI 不读",
          f"- {PACK}/：按序号复制、改好名的发票，共 {pack_n} 个文件（原文件没动）",
          f"- {MERGED}：所有发票按序号合成一份，{merged[0]} 页，直接打印" + (
              f"；序号 {'、'.join(map(str, merged[1]))} 只有 OFD 或 XML，没放进来，要打印请用同一张票的 PDF" if merged[1] else ""),
          f"- {DETAIL}：每一张的类别、是否计入、要核对的（已打码）；要核对某几张用 find 命令",
          f"- {MAP_NAME}：代号对应的真名，只给用户本人看，不要读", "", _disclaimer(), ""]
    return "\n".join(L)


def cmd_scan(a) -> int:
    out = Path(a.out).expanduser()
    today = _dt.date.fromisoformat(a.today) if a.today else _dt.date.today()
    unit = load_unit(a.unit)
    files, skipped = collect(a.paths, out)
    if not files and not skipped:
        print("没找到文件。")
        return 1
    invs, plan, bad, info = read_local(files)
    bad = skipped + bad
    print(f"读了 {len(files)} 个文件：本机读出 {len(invs)} 张票" + (f"，{len(bad)} 个没读（原因见汇总）" if bad else "") + "。")
    o_invs, ocr_failed, state = run_ocr(plan, out, a.confirm, a.no_ocr)
    if state == "stop":
        return 4
    for v in o_invs:
        if v.src in info:
            what, n = info[v.src]
            info[v.src] = (what if what.startswith("PDF") else "图片，识别", n + 1)
    for p, _ in ocr_failed:
        info.setdefault(p, ("图片，没识别出来", 0))
    invs += o_invs
    if not invs:
        out.mkdir(parents=True, exist_ok=True)
        print("一张发票都没读出来。")
        for p, why in bad + ocr_failed:
            print(f"  {shown_src(p.name)}：{why}")
        return 1 if not ocr_failed else 3
    for v in invs:
        check_amounts(v)
    extra = dedupe(invs)
    pairs, orphan = match_red(invs)
    for v in invs:
        categorize(v, unit)
    suspect_dups(invs)
    find_issues(invs, unit, a.within, today)
    counted = sorted((v for v in invs if v.counted == "是"),
                     key=lambda v: (v.date or _dt.date.max, CATS.index(v.cat) if v.cat in CATS else 99, v.seller, v.total or 0))
    for i, v in enumerate(counted, 1):
        v.seq = i
    others = [v for v in invs if v.counted != "是"]
    out.mkdir(parents=True, exist_ok=True)
    coder = Coder(out / MAP_NAME)
    apply_privacy(invs, coder)
    coder.save()
    write_detail(out / DETAIL, counted + others)
    notes = []
    try:
        write_xlsx(out / XLSX, counted, others)
    except ImportError:
        notes.append(f"没装 openpyxl，{XLSX} 没生成")
    pack_n, pn = write_pack(out, counted, coder)
    notes += pn
    try:
        merged = write_merged(out / MERGED, counted)
    except ImportError:
        merged = (0, [v.seq for v in counted])
        notes.append(f"没装 pypdf，{MERGED} 没生成")
    md = summary_md(out, info, bad, invs, counted, extra, pairs, orphan, ocr_failed, pack_n, merged, today, unit)
    (out / SUMMARY).write_text(md, encoding="utf-8")
    tot = sum((v.total or ZERO for v in counted), ZERO)
    flagged = sum(1 for v in invs if v.issues and not v.counted.startswith("否（同一张票"))
    print(f"计入 {len(counted)} 张，价税合计 {fmt(tot)} 元；要核对的 {flagged} 张。")
    for n in notes:
        print("  ⚠ " + n)
    print(f"汇总：{out / SUMMARY}（AI 只读这个）")
    if ocr_failed and any("识别失败" in w for _, w in ocr_failed):
        return 3
    return 2 if flagged or bad or ocr_failed else 0

# ================================================================ find


def cmd_find(a) -> int:
    p = Path(a.dir).expanduser() / DETAIL
    if not p.exists():
        print(f"找不到 {p}，先运行 scan")
        return 1
    kw = _n(a.keyword).lower()
    rows = []
    with p.open(encoding="utf-8-sig", newline="") as fh:
        for r in csv.DictReader(fh):
            if kw and kw not in _n(" ".join(r[c] for c in DETAIL_HEAD if c in r)).lower():
                continue
            rows.append(r)
    if not rows:
        print("没找到。")
        return 0
    cols = ["序号", "开票日期", "票种", "号码后6位", "销售方", "类别", "项目", "价税合计", "是否计入", "要核对"]
    print(_table(cols, [[r[c] for c in cols] for r in rows[:50]]))
    s = sum((D(r["价税合计"].replace(",", "")) for r in rows if r["是否计入"] == "是" and r["价税合计"]), ZERO)
    print(f"\n共 {len(rows)} 张" + ("（只列前 50 张）" if len(rows) > 50 else "") + f"，计入的价税合计 {fmt(s)} 元")
    return 0

# ================================================================ 个税

CITY_1 = set("北京 上海 天津 重庆 石家庄 太原 呼和浩特 沈阳 长春 哈尔滨 南京 杭州 合肥 福州 南昌 济南 郑州 武汉 长沙 广州 南宁 海口 "
             "成都 贵阳 昆明 拉萨 西安 兰州 西宁 银川 乌鲁木齐 大连 青岛 宁波 厦门 深圳".split())
APP_PATH = "个人所得税 App 首页「专项附加扣除填报」→ 选年度 → 选项目，按提示填（菜单以 App 当前界面为准）"
HONEST = "只填真实情况，虚报要补税并可能被处罚。"


def load_std() -> dict:
    return json.loads(STD_PATH.read_text(encoding="utf-8"))


def _read_json(path: str) -> dict:
    p = Path(path).expanduser()
    try:
        d = json.loads(p.read_text(encoding="utf-8-sig"))
    except FileNotFoundError:
        raise UserError(f"找不到 {p}") from None
    except ValueError as e:
        raise UserError(f"{p.name} 不是合法的 JSON：{e}") from None
    if not isinstance(d, dict):
        raise UserError(f"{p.name} 要写成 {{\"键\": 值}} 这样的对象，格式见 SKILL.md")
    return d


def _num(d: dict, k: str, default=0) -> Decimal:
    v = d.get(k, default)
    if v in (None, ""):
        return D(default)
    x = money(v)
    if x is None:
        raise UserError(f"「{k}」要写数字（现在是 {v!r}）")
    if x < 0:
        raise UserError(f"「{k}」不能是负数")
    return x


def _int(d: dict, k: str, default: int, lo: int = 0, hi: int = 12) -> int:
    v = d.get(k, default)
    try:
        n = int(v)
    except (TypeError, ValueError):
        raise UserError(f"「{k}」要写整数（现在是 {v!r}）") from None
    if not lo <= n <= hi:
        raise UserError(f"「{k}」要在 {lo} 到 {hi} 之间（现在是 {n}）")
    return n


def _ratio(d: dict, default=100) -> int:
    r = d.get("比例", default)
    try:
        r = int(str(r).rstrip("%"))
    except ValueError:
        raise UserError(f"「比例」只能是 100 或 50（现在是 {r!r}）") from None
    if r not in (100, 50):
        raise UserError(f"「比例」只能是 100 或 50（现在是 {r}）")
    return r


def checklist(sit: dict, std: dict) -> dict:
    """按情况算每项能扣多少。返回 {"rows": [...], "confirm": [...], "other": [...], "used": [项目名]}。"""
    S = std["专项附加扣除"]
    rows, confirm, used, other = [], [], [], []

    def add(name, per, months, ratio, total, note=""):
        rows.append({"项目": name, "每月": q2(per), "月数": months, "比例": ratio, "全年": q2(total), "说明": note})
        if name.split("（")[0] not in used:
            used.append(name.split("（")[0])

    kids = sit.get("子女") or []
    if isinstance(kids, dict):
        kids = [kids]
    for i, k in enumerate(kids, 1):
        if not isinstance(k, dict):
            raise UserError("「子女」每一项要写成 {\"阶段\": \"小学\"} 这样")
        stage = _n(k.get("阶段") or "").strip()
        m = _int(k, "月数", 12)
        r = _ratio(k)
        if re.search(r"婴幼儿|3\s*岁以下|三岁以下|未满\s*3|0\s*-\s*3", stage):
            per = D(S["3岁以下婴幼儿照护"]["每月"])
            add(f"3岁以下婴幼儿照护（第 {i} 个孩子）", per, m, r, per * m * r / 100)
        elif re.search(r"学前|幼儿园|小学|初中|高中|中职|中专|技工|职高|大专|专科|本科|大学|硕士|研究生|博士", stage):
            per = D(S["子女教育"]["每月"])
            add(f"子女教育（第 {i} 个孩子，{stage}）", per, m, r, per * m * r / 100)
        else:
            confirm.append(f"第 {i} 个孩子的阶段「{stage or '没写'}」没看懂：3 岁以下按婴幼儿照护，3 岁到博士按子女教育，"
                           "还没上学的 3 岁以上孩子也算学前教育")
    house = sit.get("住房")
    houses = house if isinstance(house, list) else [house] if house else []
    types = []
    for h in houses:
        if not isinstance(h, dict):
            raise UserError("「住房」要写成 {\"类型\": \"首套房贷\"} 或 {\"类型\": \"租房\", \"城市\": \"杭州\"}")
        t = _n(h.get("类型") or "")
        types.append("loan" if re.search(r"贷", t) else "rent" if "租" in t else "")
    if "loan" in types and "rent" in types:
        confirm.append("房贷利息和住房租金只能选一项，不能同时扣：请选一项告诉我，再算一次")
        houses = []
    for h, t in zip(houses, types):
        m = _int(h, "月数", 12)
        if t == "loan":
            per = D(S["住房贷款利息"]["每月"])
            r = _ratio(h)
            add("住房贷款利息", per, m, r, per * m * r / 100,
                "50% 只适用于夫妻婚前各自买的首套房、婚后各扣自己那套" if r == 50 else "")
            if h.get("首套") is False:
                confirm.append("住房贷款利息只扣本人或配偶的首套住房贷款，不是首套的不能扣")
        elif t == "rent":
            city = re.sub(r"市$", "", _n(h.get("城市") or "").strip())
            tiers = S["住房租金"]["档位"]
            big = h.get("市辖区户籍人口超过100万")
            if city in CITY_1:
                per, why = D(tiers[0]["每月"]), f"{city}属于{tiers[0]['城市']}"
            elif big is True:
                per, why = D(tiers[1]["每月"]), tiers[1]["城市"]
            else:
                per, why = D(tiers[2]["每月"]), tiers[2]["城市"]
                if big is None:
                    confirm.append(f"租房城市「{city or '没写'}」不在直辖市、省会、计划单列市里，先按每月 800 元算；"
                                   "这个城市市辖区户籍人口超过 100 万的是 1100 元，以 App 里选城市后显示的为准")
            add("住房租金", per, m, 100, per * m, why)
        else:
            confirm.append("「住房」的类型没看懂，请写「首套房贷」或「租房」")
    old = sit.get("老人")
    if isinstance(old, dict) and old:
        S2 = S["赡养老人"]
        m = _int(old, "月数", 12)
        if old.get("满60") is False:
            confirm.append("赡养老人要从被赡养人年满 60 周岁的当月起才能扣，还没满的先不填")
        elif old.get("独生子女") is True:
            add("赡养老人（独生子女）", D(S2["每月"]), m, 100, D(S2["每月"]) * m, "不管赡养几位老人，每月合计 3000 元")
        else:
            cap = D(S2["非独生子女每人上限"])
            how = _n(old.get("分摊") or "均摊")
            if "均" in how:
                n = old.get("子女人数")
                try:
                    n = int(n)
                except (TypeError, ValueError):
                    n = 0
                if n < 2:
                    confirm.append("非独生子女均摊要知道一共有几个子女（含你自己），请补「子女人数」")
                else:
                    per = min(q2(D(S2["每月"]) / n), cap)
                    add("赡养老人（非独生子女，均摊）", per, m, 100, per * m, f"{n} 个子女均摊，每人每月不超过 1500 元")
            else:
                per = _num(old, "每月", 0)
                if per <= 0:
                    confirm.append("约定或指定分摊要写你每月分到多少（不超过 1500 元），还要签书面分摊协议")
                else:
                    if per > cap:
                        confirm.append(f"非独生子女每人每月不超过 1500 元，你写的 {fmt(per)} 按 1500 算")
                        per = cap
                    add(f"赡养老人（非独生子女，{'指定' if '指定' in how else '约定'}分摊）", per, m, 100, per * m,
                        "要签书面分摊协议，留存备查")
    edu = sit.get("继续教育")
    if isinstance(edu, dict) and edu:
        S3 = S["继续教育"]
        if edu.get("学历"):
            m = _int(edu, "学历月数", 12)
            add("继续教育（学历）", D(S3["学历每月"]), m, 100, D(S3["学历每月"]) * m, "同一学历最长扣 48 个月")
        if edu.get("职业资格"):
            add("继续教育（职业资格）", D(S3["职业资格当年"]), 1, 100, D(S3["职业资格当年"]), "取得证书的当年扣一次")
    if sit.get("大病医疗自付") not in (None, "", 0):
        S4 = S["大病医疗"]
        x = _num(sit, "大病医疗自付")
        d = min(max(x - D(S4["起扣"]), ZERO), D(S4["上限"]))
        if d > 0:
            add("大病医疗", ZERO, 0, 100, d, f"自付 {fmt(x)} 元，超过 15,000 元的部分在 80,000 元以内扣；只在次年汇算时填")
        else:
            confirm.append(f"大病医疗自付 {fmt(x)} 元，没超过 15,000 元，不能扣")
    O = std["其他扣除"]
    for k, cap_k, name in (("个人养老金", "个人养老金", "个人养老金"), ("商业健康险", "商业健康保险", "商业健康保险")):
        if sit.get(k) not in (None, "", 0):
            x = _num(sit, k)
            cap = D(O[cap_k]["每年上限"])
            other.append({"项目": name, "全年": min(x, cap), "说明": f"每年 {fmt(cap)} 元以内据实扣" +
                          (f"（你写的 {fmt(x)} 超过上限，按上限算）" if x > cap else ""), "依据": O[cap_k]["依据"]})
    return {"rows": rows, "confirm": confirm, "other": other, "used": used}


def cmd_checklist(a) -> int:
    std = load_std()
    sit = _read_json(a.json)
    year = sit.get("年度") or _dt.date.today().year
    res = checklist(sit, std)
    out = Path(a.out).expanduser()
    out.mkdir(parents=True, exist_ok=True)
    total = sum((r["全年"] for r in res["rows"]), ZERO)
    S = std["专项附加扣除"]
    L = [f"# 专项附加扣除清单（{year} 年度）", "",
         f"按你说的情况，由 receipt_tool.py 对照 references/个税标准.json（核对日期 {std['核对日期']}）算的。{HONEST}", "",
         "## 能扣的", ""]
    if res["rows"]:
        L.append(_table(["项目", "每月（元）", "月数", "你扣的比例", "全年（元）", "说明"], [
            [r["项目"], fmt(r["每月"]) if r["月数"] else "-", r["月数"] or "-", f"{r['比例']}%", fmt(r["全年"]), r["说明"]]
            for r in res["rows"]] + [["合计", "", "", "", fmt(total), ""]]))
    else:
        L.append("按你说的情况，暂时没有能扣的专项附加扣除。")
    if res["other"]:
        L += ["", "## 其他扣除（不属于专项附加扣除，汇算时一起算）", ""]
        L.append(_table(["项目", "全年（元）", "说明"], [[o["项目"], fmt(o["全年"]), o["说明"]] for o in res["other"]]))
    if res["confirm"]:
        L += ["", "## 要再确认的", ""] + [f"- {c}" for c in res["confirm"]]
    if res["used"]:
        L += ["", "## 每项的规定和要准备的资料", ""]
        for name in res["used"]:
            s = S[name]
            L += [f"### {name}", "", f"- 时间：{s['时间']}", f"- 怎么分：{s['分摊']}"]
            if s.get("互斥"):
                L.append(f"- 注意：{s['互斥']}")
            L += [f"- 要准备：{'；'.join(s['要准备'])}", f"- 依据：{s['依据']}", ""]
        for o in res["other"]:
            L += [f"### {o['项目']}", "", f"- 依据：{o['依据']}", ""]
    T = std["时间"]
    L += ["## 什么时候、在哪里填", "",
          f"- 在哪填：{APP_PATH}。也可以把信息交给单位，由单位按月预扣时扣。",
          f"- 每年确认：{T['年度确认']}（{T['年度确认依据']}）",
          f"- 年度汇算：{T['汇算']}（{T['汇算依据']}）",
          "- 大病医疗只能在次年汇算时填；其他几项平时没填的，汇算时也可以补。", "",
          f"来源：国务院、财政部、国家税务总局公布的文件（见每项「依据」），核对日期 {std['核对日期']}；政策调整以税务局最新公告为准。", "",
          _disclaimer(), ""]
    (out / "专项附加扣除清单.md").write_text("\n".join(L), encoding="utf-8")
    js = {"年度": year, "核对日期": std["核对日期"], "专项附加扣除合计": str(total),
          "明细": {r["项目"]: str(r["全年"]) for r in res["rows"]},
          **{o["项目"].replace("商业健康保险", "商业健康险"): str(o["全年"]) for o in res["other"]},
          "要再确认": res["confirm"]}
    (out / "专项附加扣除.json").write_text(json.dumps(js, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"专项附加扣除全年合计 {fmt(total)} 元" + (f"；有 {len(res['confirm'])} 处要再确认" if res["confirm"] else ""))
    print(f"写好了：{out / '专项附加扣除清单.md'}、{out / '专项附加扣除.json'}")
    return 2 if res["confirm"] else 0


def bracket(x: Decimal, table: list) -> tuple[int, Decimal]:
    for b in table:
        if b["不超过"] is None or x <= D(b["不超过"]):
            return b["税率"], D(b["速算扣除数"])
    b = table[-1]
    return b["税率"], D(b["速算扣除数"])


def annual_tax(taxable: Decimal, std: dict) -> tuple[Decimal, int, Decimal]:
    if taxable <= 0:
        return ZERO, 0, ZERO
    r, qd = bracket(taxable, std["综合所得"]["年度税率表"])
    return q2(taxable * r / 100 - qd), r, qd


def bonus_tax(bonus: Decimal, std: dict) -> tuple[Decimal, int, Decimal]:
    if bonus <= 0:
        return ZERO, 0, ZERO
    r, qd = bracket(bonus / 12, std["全年一次性奖金"]["月度税率表"])
    return q2(max(bonus * r / 100 - qd, ZERO)), r, qd


def estimate(inc: dict, std: dict, base_dir: Path | None = None) -> dict:
    C = std["综合所得"]
    O = std["其他扣除"]
    year = int(inc.get("年度") or _dt.date.today().year - 1)
    wage, bonus = _num(inc, "工资薪金"), _num(inc, "全年一次性奖金")
    labor, auth, roy = _num(inc, "劳务报酬"), _num(inc, "稿酬"), _num(inc, "特许权使用费")
    ins = _num(inc, "三险一金")
    special = _num(inc, "专项附加扣除")
    src_special = ""
    pension_in, health_in = inc.get("个人养老金"), inc.get("商业健康险")
    if inc.get("专项附加扣除清单"):
        p = Path(inc["专项附加扣除清单"]).expanduser()
        if not p.is_absolute() and base_dir and not p.exists():
            p = base_dir / p
        js = _read_json(str(p))
        special = money(js.get("专项附加扣除合计")) or ZERO
        src_special = "（取自专项附加扣除清单）"
        pension_in = pension_in if pension_in not in (None, "") else js.get("个人养老金")
        health_in = health_in if health_in not in (None, "") else js.get("商业健康险")
    pension = min(_num({"x": pension_in}, "x"), D(O["个人养老金"]["每年上限"]))
    health = min(_num({"x": health_in}, "x"), D(O["商业健康保险"]["每年上限"]))
    other = _num(inc, "其他扣除")
    donate, donate_full = _num(inc, "公益捐赠"), _num(inc, "全额扣除的捐赠")
    prepaid = _num(inc, "已预缴税额")
    lr, rr, ar = D(str(C["劳务报酬收入额比例"])), D(str(C["特许权使用费收入额比例"])), D(str(C["稿酬收入额比例"]))
    income_amt = q2(wage + labor * lr + auth * ar + roy * rr)
    deduct = D(C["减除费用"]) + ins + special + pension + health + other

    def one(with_bonus: bool) -> dict:
        amt = income_amt + (bonus if with_bonus else ZERO)
        before = max(amt - deduct, ZERO)
        d1 = min(donate, q2(before * D(str(O["公益捐赠"]["限额比例"]))))
        d2 = min(donate_full, before - d1)
        taxable = max(before - d1 - d2, ZERO)
        tax, r, qd = annual_tax(taxable, std)
        btax, br, bqd = (ZERO, 0, ZERO) if with_bonus else bonus_tax(bonus, std)
        total = tax + btax
        diff = total - prepaid
        gross = wage + labor + auth + roy + (bonus if with_bonus else ZERO)
        F = std["免于汇算"]
        exempt = diff > 0 and year <= 2027 and (gross <= D(F["收入上限"]) or diff <= D(F["补税上限"]))
        return {"收入额": amt, "减除合计": deduct, "捐赠扣除": d1 + d2, "应纳税所得额": taxable, "综合所得税额": tax, "税率": r,
                "速算扣除数": qd, "奖金税额": btax, "奖金税率": br, "奖金速算扣除数": bqd, "应纳税额": total, "已预缴": prepaid,
                "补退": diff, "收入": gross, "可免于汇算": exempt}

    res = {"年度": year, "收入额": income_amt, "合并": one(True), "专项附加扣除": special, "专项来源": src_special,
           "明细": {"工资薪金": wage, "全年一次性奖金": bonus, "劳务报酬": labor, "稿酬": auth, "特许权使用费": roy,
                  "三险一金": ins, "个人养老金": pension, "商业健康险": health, "其他扣除": other, "公益捐赠": donate,
                  "全额扣除的捐赠": donate_full}}
    single_ok = _dt.date(year, 12, 31) <= _dt.date.fromisoformat(std["全年一次性奖金"]["单独计税截止"])
    res["单独"] = one(False) if bonus > 0 and single_ok else None
    res["单独可用"] = single_ok
    return res


def _settle(x: dict) -> str:
    d = x["补退"]
    if d > 0:
        s = f"大约要补税 {fmt(d)} 元"
        if x["可免于汇算"]:
            s += "；符合免于办理年度汇算的条件（全年综合所得收入不超过 12 万元，或补税不超过 400 元），可以不办；" \
                 "单位没有依法预扣预缴的除外"
        return s
    if d < 0:
        return f"大约可以退税 {fmt(-d)} 元（要自己在 App 里申请）"
    return "不补不退"


def cmd_estimate(a) -> int:
    std = load_std()
    jp = Path(a.json).expanduser()
    inc = _read_json(a.json)
    r = estimate(inc, std, jp.parent)
    C = std["综合所得"]
    M = r["明细"]
    out = Path(a.out).expanduser()
    out.mkdir(parents=True, exist_ok=True)
    x = r["单独"] or r["合并"]
    L = [f"# 年度汇算估算（{r['年度']} 年度）", "",
         f"按你给的数字，由 receipt_tool.py 对照 references/个税标准.json（核对日期 {std['核对日期']}）算的，"
         "以个人所得税 App 计算结果为准，本技能不代为申报。", "", "## 收入", ""]
    inc_rows = [["工资薪金", fmt(M["工资薪金"]), "100%", fmt(M["工资薪金"])]]
    for k, ratio in (("劳务报酬", C["劳务报酬收入额比例"]), ("稿酬", C["稿酬收入额比例"]), ("特许权使用费", C["特许权使用费收入额比例"])):
        if M[k]:
            inc_rows.append([k, fmt(M[k]), f"{D(str(ratio)) * 100:g}%", fmt(q2(M[k] * D(str(ratio))))])
    inc_rows.append(["合计（不含全年一次性奖金）", "", "", fmt(r["收入额"])])
    L.append(_table(["项目", "收入（元）", "算收入额的比例", "收入额（元）"], inc_rows))
    if M["劳务报酬"] or M["稿酬"] or M["特许权使用费"]:
        L.append("\n劳务报酬、特许权使用费减除 20% 后算收入额，稿酬再减按 70%，即 56%（依据见文末「来源」）。")
    L += ["", "## 扣除", ""]
    drows = [["减除费用", fmt(C["减除费用"])], ["三险一金（个人缴的部分）", fmt(M["三险一金"])],
             [f"专项附加扣除{r['专项来源']}", fmt(r["专项附加扣除"])]]
    for k in ("个人养老金", "商业健康险", "其他扣除"):
        if M[k]:
            drows.append([k, fmt(M[k])])
    drows.append(["合计", fmt(x["减除合计"])])
    L.append(_table(["项目", "全年（元）"], drows))
    if M["公益捐赠"] or M["全额扣除的捐赠"]:
        L.append(f"\n公益捐赠不超过应纳税所得额 30% 的部分可以扣，这里扣了 {fmt(x['捐赠扣除'])} 元（{std['其他扣除']['公益捐赠']['依据']}）。")

    def calc(y: dict, label: str) -> list[str]:
        s = [f"### {label}", "",
             f"- 应纳税所得额 = 收入额 {fmt(y['收入额'])} − 扣除 {fmt(y['减除合计'])}" +
             (f" − 捐赠 {fmt(y['捐赠扣除'])}" if y["捐赠扣除"] else "") + f" = {fmt(y['应纳税所得额'])} 元"]
        if y["应纳税所得额"] > 0:
            s.append(f"- 综合所得税额 = {fmt(y['应纳税所得额'])} × {y['税率']}% − 速算扣除数 {fmt(y['速算扣除数'])} = "
                     f"{fmt(y['综合所得税额'])} 元")
        else:
            s.append("- 应纳税所得额是 0，综合所得不用交税")
        if y["奖金税额"]:
            b = M["全年一次性奖金"]
            s.append(f"- 全年一次性奖金单独计税：{fmt(b)} ÷ 12 = {fmt(q2(b / 12))}，按月度税率表是 {y['奖金税率']}%、速算扣除数 "
                     f"{fmt(y['奖金速算扣除数'])}；奖金税额 = {fmt(b)} × {y['奖金税率']}% − {fmt(y['奖金速算扣除数'])} = "
                     f"{fmt(y['奖金税额'])} 元")
        s += [f"- 全年应纳税额 {fmt(y['应纳税额'])} 元，已预缴 {fmt(y['已预缴'])} 元：{_settle(y)}", ""]
        return s

    L += ["", "## 计算", ""]
    if M["全年一次性奖金"] and r["单独"]:
        L += calc(r["单独"], "全年一次性奖金单独计税") + calc(r["合并"], "全年一次性奖金并入综合所得")
        s, m = r["单独"], r["合并"]
        L += ["## 全年一次性奖金两种算法对比（只摆数字，在 App 里自己选）", "",
              _table(["", "单独计税", "并入综合所得"], [
                  ["奖金的税（元）", fmt(s["奖金税额"]), "-"], ["综合所得的税（元）", fmt(s["综合所得税额"]), fmt(m["综合所得税额"])],
                  ["全年应纳税额（元）", fmt(s["应纳税额"]), fmt(m["应纳税额"])], ["已预缴（元）", fmt(s["已预缴"]), fmt(m["已预缴"])],
                  ["补（+）或退（−）（元）", fmt(s["补退"]), fmt(m["补退"])]]), "",
              f"两种算法全年应纳税额相差 {fmt(abs(s['应纳税额'] - m['应纳税额']))} 元。一个纳税年度内单独计税只能用一次；"
              f"{std['全年一次性奖金']['依据']}。", ""]
    else:
        L += calc(r["合并"], "按综合所得计算" + ("（全年一次性奖金单独计税政策到 2027 年底，这一年度只能并入）"
                                          if M["全年一次性奖金"] and not r["单独可用"] else ""))
    L += ["## 补税还是退税", "",
          f"- {_settle(x)}" + ("（按单独计税算；并入的话见上表）" if r["单独"] else ""),
          f"- 什么时候办：{std['时间']['汇算']}。",
          f"- 免于汇算的条件：{std['免于汇算']['说明']}（{std['免于汇算']['依据']}）",
          "- 已预缴税额要包括奖金已经扣的税，以个人所得税 App「收入纳税明细查询」里单位申报的为准。", "",
          f"来源：{C['税率表依据']}；{C['依据']}；核对日期 {std['核对日期']}。", "", _disclaimer(), ""]
    (out / "年度汇算估算.md").write_text("\n".join(L), encoding="utf-8")

    def js(y):
        return None if y is None else {k: (str(v) if isinstance(v, Decimal) else v) for k, v in y.items()}
    (out / "年度汇算估算.json").write_text(json.dumps({"年度": r["年度"], "单独计税": js(r["单独"]), "并入综合所得": js(r["合并"])},
                                                 ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"全年应纳税额约 {fmt(x['应纳税额'])} 元，{_settle(x)}")
    if r["单独"]:
        print(f"奖金并入综合所得的话：全年应纳税额约 {fmt(r['合并']['应纳税额'])} 元，{_settle(r['合并'])}")
    print(f"写好了：{out / '年度汇算估算.md'}")
    return 0

# ================================================================ doctor / main


def cmd_doctor(_a) -> int:
    import platform
    import urllib.error
    import urllib.request
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    for mod, why in (("pypdfium2", "读 PDF 发票的文字"), ("pypdf", "合并打印、抽页"), ("openpyxl", "生成报销明细表"),
                     ("PIL", "照片转正、压缩")):
        try:
            m = __import__(mod)
            print(f"  ✓ {mod} {getattr(m, '__version__', '')}（{why}）")
        except ImportError:
            ok = False
            print(f"  ✗ 缺 {mod}（{why}）：重新运行一次 <运行> 会自动安装 requirements.txt 里的包")
    key = zy_spend.resolve_key()
    if not key:
        print("  ⚠ 没找到模型服务的密钥：电子发票照常整理，照片和扫描件识别不了（设置环境变量 ZHIYAN_API_KEY）")
    else:
        print(f"  ✓ 找到密钥（来自 {zy_spend.KEY_FROM}）")
        req = urllib.request.Request(zy_spend.BASE_URL + "/models",
                                     headers={"Authorization": f"Bearer {key}", "User-Agent": zy_spend.UA})
        try:
            with urllib.request.urlopen(req, timeout=20) as resp:
                ids = {m.get("id") for m in (json.loads(resp.read().decode("utf-8")).get("data") or [])}
            print(f"  ✓ 可以用识别模型 {MODEL}" if MODEL in ids else f"  ✗ 这个密钥用不了识别模型 {MODEL}，照片和扫描件识别不了")
        except urllib.error.HTTPError as e:
            print("  ✗ 密钥无效（401）" if e.code == 401 else f"  ⚠ 查模型时服务返回 HTTP {e.code}，识别时再看")
        except Exception as e:  # noqa: BLE001
            print(f"  ⚠ 连不上模型服务（{type(e).__name__}），请检查网络")
        print("  检查密钥只查询可用模型，不扣费。")
    print("全部就绪" if ok else "有缺的，见上面的 ✗")
    return 0 if ok else 1


def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(description="报销发票与个税整理", formatter_class=argparse.RawDescriptionHelpFormatter,
                                 epilog=__doc__)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("scan", help="整理发票：去重、红冲、分类、找要核对的，生成报销表和报销包")
    p.add_argument("paths", nargs="+")
    p.add_argument("--out", default="发票整理")
    p.add_argument("--unit", help="单位规则 JSON：抬头、税号、几天内、每张上限、分类")
    p.add_argument("--within", type=int, default=365, help="开票超过多少天的提醒核对（默认 365）")
    p.add_argument("--confirm", action="store_true", help="识别费用超过 ¥10 或余额不够时，用户同意后加这个")
    p.add_argument("--no-ocr", action="store_true", help="照片和扫描件不识别，只列出来")
    p.add_argument("--today", help=argparse.SUPPRESS)
    p = sub.add_parser("find", help="在打过码的发票明细里查几张")
    p.add_argument("--keyword", default="")
    p.add_argument("--dir", default="发票整理")
    p = sub.add_parser("tax", help="个税：专项附加扣除清单、年度汇算估算")
    ts = p.add_subparsers(dest="tax_cmd", required=True)
    q = ts.add_parser("checklist", help="专项附加扣除清单")
    q.add_argument("--json", required=True)
    q.add_argument("--out", default="个税整理")
    q = ts.add_parser("estimate", help="年度汇算估算")
    q.add_argument("--json", required=True)
    q.add_argument("--out", default="个税整理")
    sub.add_parser("doctor")
    a = ap.parse_args(argv)
    try:
        if a.cmd == "tax":
            return cmd_checklist(a) if a.tax_cmd == "checklist" else cmd_estimate(a)
        return {"scan": cmd_scan, "find": cmd_find, "doctor": cmd_doctor}[a.cmd](a)
    except UserError as e:
        print(f"✗ {e}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
