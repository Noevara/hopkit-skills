"""账单体检与还贷计算：支付宝、微信、银行流水分类统计，找订阅和重复扣费；房贷车贷提前还款、分期实际年化。

  scan 账单文件或文件夹 ... [--out 账单体检] [--from 2026-01] [--to 2026-10] [--rules 分类规则.json] [--big 2000]
        写「账单体检_汇总.md」「流水明细.csv」「订阅清单.csv」；退出码 0 没发现问题，2 有疑似订阅、重复扣费或退款没到账
  find --keyword 爱奇艺 [--month 2026-09] [--dir 账单体检]       在打过码的流水明细里查几笔
  loan --principal 1000000 --rate 3.1 --years 30 [--method 等额本息|等额本金] [--paid 24 | --start 2024-03]
       [--prepay 200000] [--mode both|shorten|reduce] [--fee 1%] [--out 贷款计算]
  loan --balance 800000 --left 300 --rate 3.1 ...                 只知道剩余本金和剩余期数时
  loan --json 贷款.json                                           组合贷（商贷 + 公积金），格式见 SKILL.md
  apr --principal 12000 --months 12 (--fee-rate 0.6 | --total-fee 864 | --payment 1072) [--upfront-fee 0]
  doctor
账单支持 csv、xlsx、xls；PDF 和压缩包先导出 Excel 或解压。原始账单只在本机读，输出里的个人换成〔个人N〕。
"""
from __future__ import annotations

import argparse
import csv
import datetime as _dt
import json
import math
import re
import statistics
import sys
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import zy_privacy as zp  # noqa: E402

D = Decimal
CENT = D("0.01")
ZERO = D("0.00")
MAP_NAME = "对照表_请勿发给AI.json"
SUMMARY = "账单体检_汇总.md"
DETAIL = "流水明细.csv"
SUBS = "订阅清单.csv"
BILL_EXT = {".csv", ".tsv", ".txt", ".xlsx", ".xlsm", ".xls"}
NO_EXT = {".pdf": "PDF 账单先不支持，请在 App 里导出 Excel 或 csv 版",
          ".zip": "压缩包请先自己解压（密码在导出时的短信或邮件里），再把解压出的文件给我",
          ".rar": "压缩包请先自己解压", ".7z": "压缩包请先自己解压",
          ".jpg": "截图认不了，请导出账单文件", ".jpeg": "截图认不了，请导出账单文件", ".png": "截图认不了，请导出账单文件"}


def _n(s) -> str:
    return unicodedata.normalize("NFKC", "" if s is None else str(s))


def _h(s) -> str:
    return re.sub(r"\s+", "", _n(s)).lower()


def fmt(x) -> str:
    return f"{D(x).quantize(CENT, ROUND_HALF_UP):,.2f}"


# 字母数字混排的订单编号（Apple 账单链接后面那串之类）
_ALNUM = re.compile(r"(?<![A-Za-z0-9])[A-Za-z0-9]{8,}(?![A-Za-z0-9])")


def _orderish(tok: str) -> bool:
    """字母数字来回交替很多次的才算编号；iPhone15ProMax、RTX4090 这种型号不算。"""
    flips = sum(a.isdigit() != b.isdigit() for a, b in zip(tok, tok[1:]))
    return sum(c.isdigit() for c in tok) >= 3 and flips >= 4


def _sub_orderish(s: str, repl) -> str:
    return _ALNUM.sub(lambda m: repl(m[0]) if _orderish(m[0]) else m[0], s)


def _mask(s: str) -> str:
    out = s
    for f in sorted(zp.detect(s), key=lambda f: -f.start):
        if f.tier != "suspect" and f.kind not in ("单位", "IP", "坐标", "日期"):
            out = out[:f.start] + zp.mask(f.value, f.kind) + out[f.end:]
    out = _sub_orderish(out, lambda x: x[:2] + "****" + x[-4:])
    return re.sub(r"\d{8,}", lambda m: m[0][:2] + "****" + m[0][-4:], out)


def _cut(s: str, n: int = 40) -> str:
    s = re.sub(r"\s+", " ", s or "").strip()
    return s if len(s) <= n else s[:n] + "…"


def money(v) -> Decimal | None:
    if v is None:
        return None
    s = _n(v).strip()
    s = re.sub(r"[,\s¥$元]|RMB|CNY", "", s, flags=re.I)
    neg = False
    m = re.fullmatch(r"\((.+)\)", s)
    if m:
        s, neg = m[1], True
    m = re.fullmatch(r"([+-]?)(\d+(?:\.\d+)?)", s)
    if not m:
        return None
    x = D(m[2]).quantize(CENT, ROUND_HALF_UP)
    return -x if (m[1] == "-") != neg else x

def _disclaimer() -> str:
    try:
        import zy_life
        return zy_life.disclaimer("finance")
    except Exception:  # noqa: BLE001
        return "这不是投资建议，不推荐买卖任何产品；投资有风险，做决定前请自己核实或咨询持牌机构。"

# ================================================================ 读表


class Unsupported(Exception):
    pass


def _cell(v) -> str:
    if v is None:
        return ""
    if isinstance(v, _dt.datetime):
        return v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, _dt.date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, _dt.time):
        return v.strftime("%H:%M:%S")
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() and abs(v) < 1e15 else repr(v)
    return str(v).replace("\t", " ").strip()


def _sheets(path: Path):
    """逐个工作表给出 [[单元格文字]]。"""
    ext = path.suffix.lower()
    if ext in (".csv", ".tsv", ".txt"):
        got = zp.read_text_file(path)
        if got is None:
            raise Unsupported("不是文字格式的表格")
        text = got[0]
        delim = "\t" if ext == ".tsv" or text.count("\t") > 2 * text.count(",") else ","
        yield [[_cell(c) for c in row] for row in csv.reader(text.splitlines(), delimiter=delim)]
        return
    if ext in (".xlsx", ".xlsm"):
        try:
            import openpyxl
        except ImportError as e:
            raise Unsupported("缺少 openpyxl，运行 doctor 看看") from e
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            for ws in wb.worksheets:
                yield [[_cell(c) for c in row] for row in ws.iter_rows(values_only=True)]
        finally:
            wb.close()
        return
    if ext == ".xls":
        try:
            import xlrd
        except ImportError as e:
            raise Unsupported("缺少 xlrd，运行 doctor 看看；也可以在 Excel 里另存为 xlsx") from e
        try:
            book = xlrd.open_workbook(str(path))
        except Exception as e:  # 有的银行 .xls 其实是网页或 csv
            got = zp.read_text_file(path)
            if got and "<" not in got[0][:200]:
                text = got[0]
                delim = "\t" if text.count("\t") > text.count(",") else ","
                yield [[_cell(c) for c in row] for row in csv.reader(text.splitlines(), delimiter=delim)]
                return
            raise Unsupported("这个 .xls 打不开，请在 Excel 里另存为 xlsx 再试") from e
        for sh in book.sheets():
            rows = []
            for r in range(sh.nrows):
                row = []
                for c in range(sh.ncols):
                    cell = sh.cell(r, c)
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        row.append(_cell(xlrd.xldate_as_datetime(cell.value, book.datemode)))
                    else:
                        row.append(_cell(cell.value))
                rows.append(row)
            yield rows
        return
    raise Unsupported(NO_EXT.get(ext, "认不出这种文件"))

# ================================================================ 认表头


DATE_NAMES = ["交易时间", "交易创建时间", "交易日期", "交易日", "付款时间", "记账日期", "记账日", "入账日期", "入账时间",
              "日期", "时间", "交易日期时间", "消费日期"]
FIELDS = {
    "amount": ["金额", "交易金额", "发生额", "人民币金额", "入账金额", "记账金额", "金额(人民币)", "交易金额(人民币)", "消费金额"],
    "out": ["支出", "支出金额", "借方发生额", "借方金额", "转出金额", "借方", "付款金额"],
    "in": ["收入", "收入金额", "贷方发生额", "贷方金额", "转入金额", "存入金额", "贷方", "收款金额"],
    "dir": ["收/支", "收支", "借贷标志", "收付标志", "交易方向", "借贷", "收支类型", "借/贷"],
    "party": ["交易对方", "对方户名", "对方名称", "对手方", "对方", "商户名称", "对方账户名", "对手户名", "对手信息", "收/付款方", "交易对象"],
    "acct": ["对方账号", "对方账户", "对方卡号", "对手账号"],
    "item": ["商品说明", "商品名称", "商品", "摘要", "交易摘要", "用途", "附言", "交易描述", "交易说明", "交易地点"],
    "note": ["备注"],
    "method": ["收/付款方式", "支付方式", "付款方式"],
    "status": ["交易状态", "当前状态"],
    "pcat": ["交易分类", "交易类型", "类型"],
    "order": ["交易订单号", "交易单号", "交易号", "流水号", "交易流水号"],
    "refund": ["成功退款"],
    "balance": ["余额", "账户余额"],
}
_FIELD_OF = {_h(n): f for f, names in FIELDS.items() for n in names}
_DATE_OF = {_h(n): i for i, n in enumerate(DATE_NAMES)}


def _norm_head(c: str) -> str:
    h = _h(c)
    return re.sub(r"[(（](?:元|rmb|cny)[)）]$", "", h)


def find_header(rows):
    for i, row in enumerate(rows[:80]):
        cols, dates = {}, []
        for j, c in enumerate(row):
            h = _norm_head(c)
            if not h:
                continue
            if h in _DATE_OF:
                dates.append((_DATE_OF[h], j))
            elif h in _FIELD_OF and _FIELD_OF[h] not in cols:
                cols[_FIELD_OF[h]] = j
        if dates and ({"amount", "out", "in"} & cols.keys()) and len(cols) + len(dates) >= 3:
            return i, cols, [j for _, j in sorted(dates)]
    return None

# ================================================================ 一笔流水


@dataclass
class Tx:
    src: str
    line: int
    kind: str                 # alipay / wechat / bank / card
    d: _dt.date
    tm: str
    amount: Decimal
    flow: str                 # out / in / none
    party: str = ""
    item: str = ""
    method: str = ""
    status: str = ""
    pcat: str = ""
    order: str = ""
    note: str = ""
    status_refund: Decimal = ZERO   # 原单上写着已退了多少
    refunded: Decimal = ZERO
    counted: bool = True
    skip: str = ""            # 不计入的原因（关闭失败 / 不计入消费 / 跨来源重复 / 重复导入 / 退款）
    remark: str = ""
    cat: str = ""
    is_refund: bool = False
    pending: bool = False
    shown_party: str = ""
    shown_item: str = ""

    @property
    def dt(self) -> _dt.datetime:
        t = _dt.time.fromisoformat(self.tm) if self.tm else _dt.time(0, 0)
        return _dt.datetime.combine(self.d, t)

    @property
    def net(self) -> Decimal:
        return max(ZERO, self.amount - self.refunded)

    @property
    def text(self) -> str:
        return f"{self.pcat} {self.party} {self.item}"


KIND_LABEL = {"alipay": "支付宝", "wechat": "微信", "bank": "银行流水", "card": "信用卡账单"}
_DATE_RX = re.compile(r"(20\d\d)\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})|(?<!\d)(20\d\d)(\d\d)(\d\d)(?!\d)")
_TIME_RX = re.compile(r"(?<!\d)(\d{1,2}):(\d{2})(?::(\d{2}))?")
SKIP_STATUS = re.compile(r"关闭|失败|撤销|撤回|已取消|^取消|未支付|等待付款|待付款|未付款|已冲正")
PENDING_STATUS = re.compile(r"退款中|退款处理中|处理中")


def _date_time(vals):
    d = tm = None
    for v in vals:
        v = _n(v)
        if d is None:
            m = _DATE_RX.search(v)
            if m:
                y, mo, dd = (int(x) for x in (m.groups()[:3] if m[1] else m.groups()[3:]))
                try:
                    d = _dt.date(y, mo, dd)
                except ValueError:
                    pass
                v = v[m.end():]
        if tm is None:
            m = _TIME_RX.search(v)
            if m and int(m[1]) < 24:
                tm = f"{int(m[1]):02d}:{m[2]}:{m[3] or '00'}"
    return d, tm or ""


def _status_refund(status: str, amount: Decimal) -> Decimal:
    s = _n(status)
    if re.search(r"全额退款", s):
        return amount
    m = re.search(r"已?退款\s*[(（]?\s*[¥]?\s*([\d,]+\.?\d*)", s)
    if m:
        x = money(m[1])
        if x:
            return min(abs(x), amount)
    return ZERO


def parse_file(path: Path, shown: str):
    """返回 (流水列表, 文件说明 dict)。"""
    last_err = "没找到表头（要有日期和金额两列）"
    for rows in _sheets(path):
        hd = find_header(rows)
        if not hd:
            continue
        hi, cols, dcols = hd
        heads = {_norm_head(c) for c in rows[hi]}
        pre = "\n".join(" ".join(r) for r in rows[:hi])
        if heads & {"交易订单号", "商家订单号"} or ("交易号" in heads and "交易创建时间" in heads) or \
                ("支付宝" in pre and "摘要" not in heads):
            kind = "alipay"
        elif "当前状态" in heads or re.search("微信", pre):
            kind = "wechat"
        elif re.search("信用卡", path.name + pre):
            kind = "card"
        else:
            kind = "bank"
        end = None
        m = re.search(r"终止时间\s*[:：]?\s*\[?\s*(20\d\d-\d\d-\d\d)", pre)
        if m:
            end = _dt.date.fromisoformat(m[1])

        def get(row, f):
            j = cols.get(f)
            return row[j].strip() if j is not None and j < len(row) else ""

        raw = []
        for i in range(hi + 1, len(rows)):
            row = rows[i]
            if not any(c.strip() for c in row):
                continue
            d, tm = _date_time([row[j] for j in dcols if j < len(row)])
            if d is None:
                continue
            out, inn, amt = money(get(row, "out")), money(get(row, "in")), money(get(row, "amount"))
            dirv = _n(get(row, "dir"))
            if (out and out != 0) or (inn and inn != 0):
                flow, a, signed = ("out", abs(out), None) if out and out != 0 else ("in", abs(inn), None)
            elif amt is not None and amt != 0:
                a = abs(amt)
                if "dir" in cols:
                    signed = None
                    if re.search(r"不计|中性", dirv) or dirv in ("", "/", "-"):
                        flow = "none"
                    elif re.search(r"支|借|出|付", dirv):
                        flow = "out"
                    elif re.search(r"收|贷|入", dirv):
                        flow = "in"
                    else:
                        flow = "none"
                else:
                    signed, flow = amt, ""
            else:
                continue
            raw.append((i + 1, d, tm, a, flow, signed, row))
        # 只有一列带正负号的金额：银行流水负数是支出，信用卡账单正数是消费
        if kind == "bank" and raw and all(r[5] is not None for r in raw):
            neg = [r for r in raw if r[5] < 0]
            if neg and len(neg) * 3 < len(raw) and all(re.search("还款|存入|退款|返现", " ".join(r[6])) for r in neg):
                kind = "card"
        txs = []
        for ln, d, tm, a, flow, signed, row in raw:
            if signed is not None:
                flow = ("out" if signed > 0 else "in") if kind == "card" else ("out" if signed < 0 else "in")
            t = Tx(path.name, ln, kind, d, tm, a, flow,
                   party=get(row, "party"), item=get(row, "item"), method=get(row, "method"),
                   status=get(row, "status"), pcat=get(row, "pcat"), order=re.sub(r"\s", "", get(row, "order")),
                   note=get(row, "note"))
            if t.party in ("/", "-"):
                t.party = ""
            if t.note in ("/", "-"):
                t.note = ""
            rf = money(get(row, "refund"))
            t.status_refund = min(abs(rf), a) if rf else _status_refund(t.status, a)
            txs.append(t)
        if not txs:
            last_err = "找到了表头，但下面没有能认出的流水"
            continue
        end = end or max(t.d for t in txs)
        return txs, {"file": shown, "kind": KIND_LABEL[kind], "rows": len(txs), "end": end}
    raise Unsupported(last_err)

# ================================================================ 分类


def _kw(*words):
    return re.compile("|".join(words), re.I)


SPECIFIC = [
    ("居住缴费", _kw("房租", "租金", "物业", "水费", "电费", "燃气", "天然气", "国家电网", "南方电网", "供电", "自来水", "水务",
                 "暖气", "供暖", "自如", "相寓", "网上国网")),
    ("手续费利息", _kw("手续费", "利息(?!收入|收益)", "滞纳金", "违约金", "信用卡年费", "账户管理费", "短信服务费", "分期服务费",
                   "年费(?=.*(?:信用卡|银行|卡))", "跨行费", "取现费")),
    ("贷款还款", _kw("房贷", "车贷", "按揭", "个人贷款", "个贷", "贷款还款", "还贷", "消费贷")),
    ("保险", _kw("保险", "保费", "人寿", "财险", "百万医疗", "重疾险", "意外险", "车险", "众安")),
    # 放在会员订阅前面：云服务的「包月」、AI 和软件的会员归这里；支付宝常把云服务充值分到日用百货
    ("软件和云服务", _kw("阿里云", "腾讯云", "华为云", "百度智能云", "火山引擎", "云服务器", "云电脑", "域名", "dynadot", "godaddy",
                     "namecheap", "cloudflare", "(?<![a-z])aws(?![a-z])", "github", "算力", "大模型", "api(?![a-z])",
                     "微软", "microsoft", "adobe", "jetbrains", "chatgpt", "openai", "anthropic", "claude",
                     "cursor", "月之暗面", "深度求索", "deepseek", "智谱", "秘塔", "kimi")),
    ("会员订阅", _kw("会员(?!店|商店|日|价)","自动续费", "连续包月", "连续包季", "连续包年", "包月", "包年", "年卡", "季卡", "订阅",
                 "爱奇艺", "腾讯视频", "优酷", "芒果tv", "哔哩哔哩", "bilibili", "网易云音乐", "qq音乐", "酷狗", "酷我",
                 "喜马拉雅", "百度网盘", "夸克", "icloud", "apple music", "app store", "88vip", "plus会员", "wps",
                 "keep", "netflix", "spotify", "迅雷", "盐选", "微信读书", "年费", r"apple\.com/bill")),
    ("通讯", _kw("话费", "流量", "宽带", "中国移动", "中国联通", "中国电信", "移动通信", "手机充值", "手机缴费")),
]
GENERAL = [
    ("交通", _kw("地铁", "公交", "轨道交通", "滴滴", "出租车", "打车", "曹操出行", "高德打车", "哈啰", "单车", "加油", "中石化",
               "中石油", "停车", "etc", "高速", "12306", "铁路", "航空", "机票", "大巴", "客运", "共享汽车", "地铁乘车")),
    ("旅行住宿", _kw("酒店", "宾馆", "携程", "飞猪", "去哪儿", "民宿", "airbnb", "景区", "门票", "华住", "汉庭", "全季", "如家",
                 "锦江之星", "亚朵", "维也纳", "桔子水晶")),
    ("买菜日用", _kw("超市", "便利店", "盒马", "叮咚", "朴朴", "美团买菜", "多多买菜", "美团优选", "永辉", "沃尔玛", "家乐福",
                 "大润发", "全家", "罗森", "7-?11", "7-?eleven", "水产", "豆腐", "物美", "菜市场", "生鲜", "水果", "日用")),
    ("餐饮", _kw("外卖", "饿了么", "美团(?!.*(?:买菜|优选|单车|打车|酒店|会员))", "餐饮", "餐厅", "饭店", "面馆", "小吃", "咖啡",
               "星巴克", "瑞幸", "奶茶", "蜜雪", "喜茶", "麦当劳", "肯德基", "必胜客", "火锅", "烧烤", "食堂", "快餐", "早餐",
               "茶饮", "烘焙", "面包", "luckin", "库迪", "cotti", "manner", "tims", "茶姬", "茶百道", "古茗", "沪上阿姨",
               "书亦", "一点点", "拉面", "牛肉面", "米线", "米粉", "饺子", "包子", "馄饨", "汉堡", "炸鸡", "华莱士", "塔斯汀",
               "甜品", "蛋糕", "烤肉", "串串", "冒菜", "麻辣烫", "酸菜鱼", "披萨", "寿司", "海底捞", "老乡鸡", "小笼", "煲仔")),
    ("医疗", _kw("医院", "诊所", "药房", "药店", "医保", "挂号", "体检", "口腔", "牙科", "眼科")),
    ("教育", _kw("学费", "培训", "课程", "教育", "网课", "书店", "考试", "报名费", "学而思", "新东方")),
    ("娱乐", _kw("电影", "影城", "影院", "ktv", "游戏", "steam", "网吧", "健身", "游泳", "演出", "大麦", "猫眼", "剧本杀", "密室")),
    ("生活服务", _kw("快递", "顺丰", "中通", "圆通", "韵达", "申通", "极兔", "中国邮政(?!储蓄)", "邮政快递", "(?<![a-z])ems(?![a-z])", "菜鸟", "京东物流", "闪送", "跑腿",
                 "理发", "美发", "造型", "发型", "美甲", "洗衣", "干洗", "家政", "保洁", "维修", "开锁", "搬家")),
    ("购物", _kw("淘宝", "天猫", "京东", "拼多多", "唯品会", "抖音电商", "得物", "闲鱼", "苏宁", "亚马逊", "小米", "商城",
               "旗舰店", "专卖店", "服饰", "数码", "苹果官网", "apple store", "优衣库", "名创优品", "宜家")),
    ("转账红包", _kw("转账", "汇款", "红包", "群收款", "亲属卡", "二维码收款", "aa收款")),
]
PCAT = {"餐饮美食": "餐饮", "日用百货": "买菜日用", "交通出行": "交通", "爱车养车": "交通", "住房物业": "居住缴费",
        "充值缴费": "居住缴费", "医疗健康": "医疗", "教育培训": "教育", "文化休闲": "娱乐", "运动户外": "娱乐",
        "酒店旅游": "旅行住宿", "服饰装扮": "购物", "数码电器": "购物", "美容美发": "生活服务", "母婴亲子": "购物",
        "家居家装": "购物", "宠物": "购物", "转账红包": "转账红包", "保险": "保险", "生活服务": "生活服务"}
NONSPEND_PCAT = {"投资理财", "信用借还", "账户存取"}
NONSPEND = _kw("信用卡还款", "还信用卡", "信用卡.{0,6}还款", "花呗.{0,6}还款", "还款.{0,4}花呗", "白条.{0,6}还款", "借呗.{0,6}还款",
               "余额宝", "零钱通", "理财通", "基金", "申购", "赎回", "理财", "零钱充值", "余额充值", "充值.?零钱", "零钱提现",
               "余额提现", "^提现", "提现到", "转入零钱", "自动转入", "收益发放", "证券", "银证转账", "本人账户", "本人转账",
               "转到本人", "卡卡转账", "黄金积存")
INCOME = [("工资", _kw("工资", "代发", "薪", "奖金", "报销")), ("利息收益", _kw("利息", "收益", "结息")),
          ("转账红包", _kw("转账", "红包", "收款"))]
NO_SUB = {"餐饮", "交通", "买菜日用", "转账红包", "居住缴费", "贷款还款", "手续费利息", "旅行住宿", "生活服务"}


def load_rules(path: str | None) -> list[tuple[str, str]]:
    if not path:
        return []
    p = Path(path).expanduser()
    if not p.exists():
        raise SystemExit(f"找不到分类规则文件：{p}")
    data = json.loads(p.read_text(encoding="utf-8-sig"))
    if isinstance(data, dict) and isinstance(data.get("规则"), dict):
        data = data["规则"]
    if not isinstance(data, dict):
        raise SystemExit("分类规则要写成 {\"关键词\": \"分类\"}，见 references/分类规则.md")
    return sorted(((str(k), str(v)) for k, v in data.items() if str(k).strip()), key=lambda kv: -len(kv[0]))


def categorize(t: Tx, rules) -> None:
    text = _n(t.text)
    low = text.lower()
    for k, v in rules:
        if _n(k).lower() in low:
            if v in ("不计入", "不计入消费", "不算"):
                t.counted, t.skip, t.remark = False, "不计入消费", f"分类规则「{k}」：不计入"
                t.cat = "不计入"
            else:
                t.cat = v
            return
    if t.flow == "in":
        for name, rx in INCOME:
            if rx.search(text):
                t.cat = name
                return
        t.cat = "其他收入"
        return
    for name, rx in SPECIFIC:
        # 转给个人的备注里写了 api、kimi 之类的，不算买软件（备注写房租的照样归居住缴费）
        if name == "软件和云服务" and is_person(t):
            continue
        if rx.search(text):
            t.cat = name
            return
    pc = _n(t.pcat).strip()
    if t.kind == "alipay" and pc in PCAT:
        t.cat = PCAT[pc]
        return
    for name, rx in GENERAL:
        if rx.search(text):
            t.cat = name
            return
    t.cat = "其他"

# ================================================================ 清理：关闭、退款、不计入、去重


_CO = re.compile(r"[（(][^)）]*[)）]|有限责任公司|股份有限公司|有限公司|集团|科技|网络|信息|技术|电子商务|商贸|贸易|文化传媒|传媒|分公司|公司")
_GENERIC = re.compile(r"^(?:支付宝|财付通|微信支付|微信|银联|银联在线|网银在线|云闪付|拉卡拉|快钱|apple|appstore|苹果|google|"
                      r"消费|快捷支付|网上支付|银联消费|pos消费|转账)?$")


def _key(s: str) -> str:
    s = _CO.sub("", _n(s).lower())
    s = re.sub(r"^(?:支付宝|财付通|微信支付|微信|银联|快捷支付|消费)[-_—:：\s]*(?=\S)", "", s)
    return re.sub(r"[\d\s\-_*#.:：·•,，/、()（）\[\]【】]+", "", s)[:20]


def merchant_key(t: Tx) -> str:
    k = _key(t.party)
    if _GENERIC.match(k):
        item = re.sub(r"订单号?|单号|编号|[a-z]*\d{4,}", "", _sub_orderish(_n(t.item), lambda x: "").lower())
        item = re.sub(r"^退款[-_—:：\s]*|[-_—:：\s]*退款$", "", item)
        k = (k + "|" if k else "") + _key(item)[:14]
    return k


def drop_closed(txs):
    for t in txs:
        if SKIP_STATUS.search(_n(t.status)):
            t.counted, t.skip, t.remark = False, "关闭失败", f"状态是「{t.status}」，钱没有付出去"


def drop_reimport(txs):
    """同一份账单给了两次、或几次导出的时间段有重叠。"""
    seen, n = {}, 0
    for t in txs:
        if not t.counted:
            continue
        k = (t.kind, t.order, t.amount, t.flow) if t.order else (t.kind, t.dt, t.amount, t.flow, t.party, t.item)
        if k in seen and seen[k] != t.src or (t.order and k in seen):
            t.counted, t.skip, t.remark = False, "重复导入", "和另一份账单里的同一笔重复（导出的时间段有重叠）"
            n += 1
        else:
            seen.setdefault(k, t.src)
    return n


def match_refunds(txs):
    unmatched = []
    outs = [t for t in txs if t.flow == "out" and t.skip in ("", "关闭失败")]
    for r in txs:
        if r.flow == "out" or not re.search("退款", _n(r.text + r.status)) or r.skip == "重复导入":
            continue
        r.is_refund = True
        if PENDING_STATUS.search(_n(r.status)):
            r.counted, r.skip, r.remark = False, "退款", "退款还在处理"
            continue
        if r.skip == "关闭失败":
            continue
        rk = merchant_key(r)
        ritem = re.sub(r"^退款[-_—:：\s]*|[-_—:：\s]*退款$", "", _n(r.item))
        best = None
        for o in outs:
            if o.dt > r.dt or (r.d - o.d).days > 180 or o.kind != r.kind and r.kind in ("alipay", "wechat"):
                continue
            if o.status_refund == ZERO and o.refunded + r.amount > o.amount:
                continue
            same = merchant_key(o) == rk or (o.order and r.order and (o.order in r.order or r.order in o.order)) or \
                (len(ritem) >= 4 and (ritem in _n(o.item) or _n(o.item)[:8] in ritem and len(_n(o.item)) >= 4))
            if same and (best is None or o.dt > best.dt):
                best = o
        r.counted, r.skip = False, "退款"
        if best is None:
            r.remark = "没找到原来那笔（可能在账单时间范围之外），不算收入"
            unmatched.append(r)
        elif best.skip == "关闭失败":
            r.remark = "原来那笔是关闭状态，已经没计入"
        elif best.status_refund > ZERO:
            best.refunded = best.status_refund
            r.remark = f"已冲抵 {best.d} 那笔（原单上写着已退款）"
        else:
            best.refunded = min(best.amount, best.refunded + r.amount)
            r.remark = f"已冲抵 {best.d} 那笔"
    for o in outs:   # 原单写着已退款、但账单里没有退款那一行
        if o.status_refund > o.refunded:
            o.refunded = o.status_refund
    return unmatched


def mark_nonspend(txs, rules):
    for t in txs:
        if not t.counted:
            continue
        categorize(t, rules)
        if not t.counted:
            continue
        if t.cat in ("其他", "其他收入") or t.flow == "none":
            pc = _n(t.pcat).strip()
            if t.flow == "none" or pc in NONSPEND_PCAT or NONSPEND.search(_n(t.text)) or \
                    (t.kind == "card" and t.flow == "in" and "还款" in t.text):
                t.counted, t.skip = False, "不计入消费"
                t.remark = "不计收支" if t.flow == "none" else "还款、理财、充值提现或自己账户之间转钱，不算花销"
                t.cat = "不计入"
        if PENDING_STATUS.search(_n(t.status)) and t.flow == "out":
            t.pending = True


_VIA = re.compile(r"支付宝|财付通|微信|alipay|tenpay|wechat|wxpay", re.I)
_OWN_BALANCE = re.compile(r"余额|零钱|花呗|白条|亲属卡|信用购|余额宝|月付")


def dedupe_cross(txs):
    """银行、信用卡里经支付宝 / 微信付的那笔，和支付宝 / 微信账单里用银行卡付的那笔是同一笔。"""
    plat = [t for t in txs if t.counted and t.kind in ("alipay", "wechat") and t.flow == "out"
            and not _OWN_BALANCE.search(_n(t.method))]
    banks = [t for t in txs if t.counted and t.kind in ("bank", "card") and t.flow == "out" and _VIA.search(t.text)]
    pairs = []
    for b in banks:
        for p in plat:
            gap = abs((b.d - p.d).days)
            if p.amount == b.amount and gap <= 2:
                pairs.append((gap, abs((b.dt - p.dt).total_seconds()), id(b), id(p), b, p))
    pairs.sort(key=lambda x: x[:2])
    used, n, total = set(), 0, ZERO
    for _, _, ib, ip, b, p in pairs:
        if ib in used or ip in used:
            continue
        used |= {ib, ip}
        b.counted, b.skip = False, "跨来源重复"
        b.remark = f"和{KIND_LABEL[p.kind]}账单里 {p.d} 那笔是同一笔，只算一次"
        n += 1
        total += b.amount
    return n, total

# ================================================================ 隐私


_MERCHANT = re.compile(r"店|公司|超市|商行|商户|餐|厅|馆|酒店|集团|中心|银行|医院|学校|科技|有限|商城|旗舰|平台|服务|美团|淘宝|"
                       r"京东|支付宝|微信|财付通|铁路|地铁|公交|物业|电网|自来水|燃气|保险|基金|证券|政府|税务|社保|医保|"
                       r"[A-Za-z]{3,}|\d{3,}|部|局|所|站|院|会|社|厂|行$|铺|坊|堂|屋|宝$|余额|零钱|花呗|白条|借呗|理财|充值|提现|"
                       r"退款|红包|超市|面$|饭|菜|茶|咖啡|五金|水果|药|鲜")
_PERSON_PCAT = re.compile(r"转账|汇款|红包|收款|亲属卡|aa|面对面")
# 平台标明是商户消费的，名字像人名也多半是店名（周黑鸭、华莱士），不按姓氏猜
_MERCHANT_PCAT = re.compile(r"商户消费|餐饮美食|日用百货|交通出行|服饰装扮|数码电器|文化休闲|充值缴费|酒店旅游|美容美发|母婴亲子|"
                            r"家居家装|教育培训|医疗健康|运动户外|爱车养车|住房物业|投资理财|信用借还|账户存取|生活服务")


# 微信、支付宝里这几种交易的对方只会是人：名字再怪（「备注名-说明 (昵称)」、英文昵称）也按个人处理
_P2P_TYPE = re.compile(r"^(?:转账|微信红包|红包|亲属卡|群收款|面对面|赞赏|二维码收款|aa收款)|转账$|红包$", re.I)
_ORG = re.compile(r"有限公司|公司|集团|银行|医院|学校|政府|税务|社保|医保|基金|证券|保险")
_PERSONAL_NAME = re.compile(f"[{zp._SURNAMES}][一-鿿]{{1,2}}")


def is_person(t: Tx) -> bool:
    p = _n(t.party).strip()
    if not p:
        return False
    if t.kind in ("wechat", "alipay") and _P2P_TYPE.search(_n(t.pcat).strip()) and not _ORG.search(p):
        return True
    if len(p) > 12 or _MERCHANT.search(p):
        return False
    if "*" in p:
        return True
    cjk = re.fullmatch(r"[一-鿿·]{2,8}", p)
    if cjk and _PERSON_PCAT.search(_n(t.pcat + " " + t.item).lower()):
        return True
    if not _PERSONAL_NAME.fullmatch(p):
        return False
    # 平台写着商户消费、但没有商品说明的，多半是个人经营收款码，对方是店主真名
    return not _MERCHANT_PCAT.search(_n(t.pcat)) or _n(t.item).strip() in ("", "/", "-")


def _name_parts(p: str) -> list[str]:
    """「备注名-说明 (昵称)」里单独出现的名字和昵称，说明栏里碰到也要换成代号。"""
    out = [p]
    m = re.fullmatch(r"(.+?)\s*[(（](.+)[)）]", p)
    outer, inner = (m[1], m[2]) if m else (p, "")
    first = re.split(r"[-~—_·\s]+", outer.strip())[0]
    for x in (first, inner.strip()):
        if len(x) >= 2 and x != p and not _MERCHANT.search(x):
            out.append(x)
    return out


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


def apply_privacy(txs, coder: Coder):
    alias: dict[str, str] = {}
    for t in txs:
        if is_person(t):
            p = _n(t.party).strip()
            t.shown_party = coder.code(p)
            for x in _name_parts(p):
                alias.setdefault(x, t.shown_party)
        else:
            t.shown_party = _mask(_n(t.party).strip())
    keys = sorted((x for x in alias if len(x) >= 2), key=len, reverse=True)
    rx = re.compile("|".join(re.escape(x) for x in keys)) if keys else None
    for t in txs:
        item = _n(t.item) + (f"（备注：{_n(t.note)}）" if t.note else "")
        if rx:
            item = rx.sub(lambda m: alias[m[0]], item)
        t.shown_item = _mask(item)


def shown_src(name: str) -> str:
    """文件名里的日期范围（20260501-20261031）留着，卡号、手机号打码。"""
    out = name
    for f in sorted(zp.detect(name), key=lambda f: -f.start):
        if f.tier != "suspect" and f.kind in ("手机", "电话", "银行卡", "身份证", "邮箱"):
            out = out[:f.start] + zp.mask(f.value, f.kind) + out[f.end:]
    return re.sub(r"\d{11,}", lambda m: m[0][:2] + "****" + m[0][-4:], out)

# ================================================================ 找问题


PERIODS = [("每周", 7, 6, 8), ("每月", 30, 26, 35), ("每季", 91, 85, 97), ("每年", 365, 350, 380)]
SUB_KW = re.compile(r"自动续费|连续包月|连续包季|连续包年|包月|包季|包年|年费|年卡|季卡|月卡|会员|订阅|续费", re.I)


def _clusters(rows):
    groups: list[list[Tx]] = []
    for t in sorted(rows, key=lambda t: t.dt):
        for g in groups:
            med = statistics.median([x.amount for x in g])
            if abs(t.amount - med) <= med * D("0.2"):
                g.append(t)
                break
        else:
            groups.append([t])
    return groups


def _item_key(t: Tx) -> str:
    return _key(_sub_orderish(_n(t.item), lambda x: ""))[:14]


def find_subs(txs, end: _dt.date):
    by = defaultdict(list)
    for t in txs:
        if t.counted and t.flow == "out" and t.cat not in NO_SUB and t.net > 0:
            by[merchant_key(t)].append(t)
    subs = []
    for key, rows in by.items():
        # 带包月、会员字样的按商品归在一起（云服务一次买几台、金额各不相同）；没带的按金额归，和它们分开算
        kw_rows = defaultdict(list)
        plain = []
        for t in rows:
            if SUB_KW.search(_n(t.text)):
                kw_rows[_item_key(t)].append(t)
            else:
                plain.append(t)
        groups = [(True, g) for g in kw_rows.values()] + [(False, g) for g in _clusters(plain)]
        for kw, g in groups:
            if not kw:
                # 没写包月、会员的，只认每次金额一样的（常买的咖啡、网购金额差不多，但不会分毫不差）
                ref = g[-1].net
                g = [t for t in g if abs(t.net - ref) <= max(ref * D("0.01"), CENT)]
            dates = sorted({t.d for t in g})
            gaps = [(b - a).days for a, b in zip(dates, dates[1:])]
            period = None
            if gaps:
                med = statistics.median(gaps)
                for name, days, lo, hi in PERIODS:
                    need = 2 if name == "每年" else 3
                    steady = sum(lo <= x <= hi for x in gaps) * 3 >= len(gaps) * 2
                    if lo <= med <= hi and len(dates) >= need and steady:
                        period = (name, days)
                        break
                if period is None and kw and len(dates) == 2:
                    for name, days, lo, hi in PERIODS:
                        if lo <= med <= hi:
                            period = (name, days)
                            break
            if period is None and not kw:
                continue
            irregular = period is None and len(dates) >= 2
            if irregular:
                period = ("周期不确定（间隔不规律）", 0)
            elif period is None:
                txt = _n(" ".join(t.text for t in g))
                if re.search("包年|年费|年卡|年度", txt):
                    period = ("每年（按名称推测）", 365)
                elif re.search("包季|季卡", txt):
                    period = ("每季（按名称推测）", 91)
                elif re.search("包月|月卡|月度", txt):
                    period = ("每月（按名称推测）", 30)
                else:
                    period = ("周期不确定", 0)
            last = g[-1]
            per_year = None
            # 只扣过 1 次的不往上推一年（包年的除外，一年就是这一笔）
            if period[1] and (len(dates) >= 2 or period[1] >= 365):
                per_year = (last.net * D(365) / D(period[1])).quantize(CENT, ROUND_HALF_UP)
            nxt = last.d + _dt.timedelta(days=period[1]) if period[1] else None
            if period[1] and (end - last.d).days > period[1] * 1.5:
                state = "可能已停（很久没扣了）"
            elif len(dates) == 1:
                state = "只扣过 1 次，可能是订阅"
            elif irregular:
                state = f"分 {len(dates)} 天扣的，间隔不规律，可能是按量买的"
            else:
                state = "还在扣"
            name = _sub_name(last)
            if kw and len(kw_rows) > 1 and _item_key(last) and last.shown_item not in name:
                name = _cut(f"{name} · {last.shown_item}", 30)
            subs.append({"name": name, "period": period[0], "each": last.net, "count": len(g),
                         "total": sum((t.net for t in g), ZERO), "per_year": per_year, "first": g[0].d, "last": last.d,
                         "next": nxt, "method": _cut(_mask(_n(last.method)) or KIND_LABEL[last.kind], 20),
                         "src": KIND_LABEL[last.kind], "cat": last.cat, "state": state, "rows": g})
    subs.sort(key=lambda s: -(s["per_year"] or s["total"]))
    return subs


def _sub_name(t: Tx) -> str:
    p = t.shown_party or ""
    if _GENERIC.match(_key(t.party)) or not p:
        return _cut(f"{p} · {t.shown_item}" if p else t.shown_item, 30)
    return _cut(p, 30)


def find_dups(txs):
    by = defaultdict(list)
    for t in txs:
        if not t.counted or t.flow != "out" or t.refunded > 0 or t.cat in ("交通", "转账红包"):
            continue
        if t.cat in ("餐饮", "买菜日用") and t.amount < 20:
            continue
        by[(merchant_key(t), t.amount)].append(t)
    out = []
    for rows in by.values():
        rows.sort(key=lambda t: t.dt)
        for a, b in zip(rows, rows[1:]):
            if a.tm and b.tm:
                close = 0 <= (b.dt - a.dt).total_seconds() <= 600 and a.d == b.d
            else:
                close = a.d == b.d
            if close and not (a.order and a.order == b.order):
                out.append((a, b))
    return out

# ================================================================ scan


def collect(paths, out_dir: Path):
    files, notes = [], []
    for raw in paths:
        p = Path(raw).expanduser()
        if not p.exists():
            notes.append(f"找不到：{shown_src(p.name)}")
            continue
        cand = sorted(x for x in p.rglob("*") if x.is_file()) if p.is_dir() else [p]
        for f in cand:
            if out_dir in f.resolve().parents or f.name in (DETAIL, SUBS, MAP_NAME) or f.name.startswith(("~$", ".")):
                continue
            ext = f.suffix.lower()
            if ext in BILL_EXT:
                files.append(f)
            elif ext in NO_EXT:
                notes.append(f"{shown_src(f.name)}：{NO_EXT[ext]}")
            elif not p.is_dir():
                notes.append(f"{shown_src(f.name)}：认不出这种文件，请导出 csv 或 Excel")
    return files, notes


def _month_ok(d: _dt.date, lo: str | None, hi: str | None) -> bool:
    s = d.isoformat()
    if lo and s[:len(lo)] < lo:
        return False
    if hi and s[:len(hi)] > hi:
        return False
    return True


def cmd_scan(a) -> int:
    out_dir = Path(a.out).expanduser().resolve()
    files, notes = collect(a.paths, out_dir)
    rules = load_rules(a.rules)
    txs, infos = [], []
    for f in files:
        try:
            got, info = parse_file(f, shown_src(f.name))
        except Unsupported as e:
            if f.suffix.lower() in (".txt",):
                continue
            notes.append(f"{shown_src(f.name)}：{e}")
            continue
        except Exception as e:  # noqa: BLE001
            notes.append(f"{shown_src(f.name)}：读的时候出错（{type(e).__name__}），请在 Excel 里另存为 xlsx 再试")
            continue
        keep = [t for t in got if _month_ok(t.d, a.date_from, a.date_to)]
        info["kept"] = len(keep)
        infos.append(info)
        txs.extend(keep)
    if not txs:
        print("没有读到流水。")
        for n in notes:
            print("  " + n)
        print("支付宝、微信要导出「用于个人对账」的版本（csv 或 xlsx），银行导出 Excel 或 csv。见 references/怎么导出账单.md")
        return 1
    txs.sort(key=lambda t: (t.dt, t.src, t.line))
    end = max(i["end"] for i in infos)
    if a.date_to:
        hi = a.date_to + ("-31" if len(a.date_to) == 7 else "")
        try:
            end = min(end, _dt.date.fromisoformat(hi))
        except ValueError:
            pass
    drop_closed(txs)
    n_reimport = drop_reimport(txs)
    unmatched = match_refunds(txs)
    mark_nonspend(txs, rules)
    n_dup_cross, amt_dup_cross = dedupe_cross(txs)
    for t in txs:
        if t.pending:
            t.remark = (t.remark + "；" if t.remark else "") + "退款还在处理"
    out_dir.mkdir(parents=True, exist_ok=True)
    coder = Coder(out_dir / MAP_NAME)
    apply_privacy(txs, coder)
    coder.save()

    subs = find_subs(txs, end)
    dups = find_dups(txs)
    pend = [t for t in txs if (t.pending or (t.is_refund and PENDING_STATUS.search(_n(t.status))))
            and (end - t.d).days > 7]
    spend = [t for t in txs if t.counted and t.flow == "out"]
    income = [t for t in txs if t.counted and t.flow == "in"]

    write_detail(out_dir / DETAIL, txs)
    write_subs(out_dir / SUBS, subs)
    md = summary_md(a, infos, notes, txs, spend, income, subs, dups, pend, unmatched, n_reimport,
                    n_dup_cross, amt_dup_cross, end)
    (out_dir / SUMMARY).write_text(md, encoding="utf-8")

    total = sum((t.net for t in spend), ZERO)
    print(f"读了 {len(infos)} 个文件、{len(txs)} 笔流水；计入支出 {len(spend)} 笔，合计 {fmt(total)} 元；"
          f"收入 {fmt(sum((t.amount for t in income), ZERO))} 元")
    print(f"疑似订阅 {len(subs)} 个，疑似重复扣费 {len(dups)} 处，退款超过 7 天没到 {len(pend)} 笔，"
          f"跨来源去重 {n_dup_cross} 笔")
    for n in notes:
        print("提示：" + n)
    print(f"汇总（给 AI 读）：{out_dir / SUMMARY}")
    print(f"流水明细（已打码，Excel 可打开）：{out_dir / DETAIL}")
    print(f"对照表（原文，不要发给 AI）：{out_dir / MAP_NAME}")
    return 2 if (subs or dups or pend) else 0


DETAIL_HEAD = ["日期", "时间", "来源", "收/支", "金额", "已退款", "计入金额", "分类", "是否计入", "对方", "说明", "支付方式",
               "状态", "订单号后6位", "备注", "原文件行"]


def write_detail(path: Path, txs):
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(DETAIL_HEAD)
        for t in txs:
            flow = {"out": "支出", "in": "收入", "none": "不计"}[t.flow]
            w.writerow([t.d.isoformat(), t.tm, KIND_LABEL[t.kind], flow, f"{t.amount:.2f}", f"{t.refunded:.2f}",
                        f"{t.net:.2f}" if t.counted else "0.00", t.cat or "", "是" if t.counted else f"否（{t.skip}）",
                        t.shown_party, _cut(t.shown_item, 60), _mask(_n(t.method)), _n(t.status),
                        t.order[-6:] if t.order else "", t.remark, f"{shown_src(t.src)}:{t.line}"])


def write_subs(path: Path, subs):
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["名称", "分类", "周期", "每次金额", "扣了几次", "合计", "一年大约", "第一次", "最近一次", "下次大概", "扣款方式",
                    "账单来源", "状态"])
        for s in subs:
            w.writerow([s["name"], s["cat"], s["period"], f"{s['each']:.2f}", s["count"], f"{s['total']:.2f}",
                        f"{s['per_year']:.2f}" if s["per_year"] is not None else "", s["first"], s["last"],
                        s["next"] or "", s["method"], s["src"], s["state"]])


def _table(head, rows):
    out = ["| " + " | ".join(head) + " |", "|" + "---|" * len(head)]
    out += ["| " + " | ".join(str(c).replace("|", "/") for c in r) + " |" for r in rows]
    return "\n".join(out)


def summary_md(a, infos, notes, txs, spend, income, subs, dups, pend, unmatched, n_reimport, n_dup_cross,
               amt_dup_cross, end) -> str:
    L = ["# 账单体检汇总", "",
         "本文件由 bill_tool.py 生成，金额都是脚本算的；对方是个人的已换成〔个人N〕，订单号只留后 6 位。", ""]
    d0, d1 = min(t.d for t in txs), max(t.d for t in txs)
    months = sorted({t.d.strftime("%Y-%m") for t in spend}) or [d0.strftime("%Y-%m")]
    L += [f"流水日期：{d0} 到 {d1}（账单截止 {end}）" + (f"；只算了 {a.date_from or '…'} 到 {a.date_to or '…'}"
                                                   if a.date_from or a.date_to else ""), ""]
    L += ["## 读了哪些文件", "", _table(["文件", "认成", "流水行数", "在时间范围内"],
                                    [[i["file"], i["kind"], i["rows"], i["kept"]] for i in infos]), ""]
    if notes:
        L += ["没读的文件：", ""] + [f"- {n}" for n in notes] + [""]
    sk = Counter(t.skip for t in txs if not t.counted)
    sk_amt = defaultdict(lambda: ZERO)
    for t in txs:
        if not t.counted:
            sk_amt[t.skip] += t.amount
    refunded = [t for t in spend if t.refunded > 0]
    L += ["## 去重和跳过", "",
          f"- 关闭、失败、撤销的：{sk['关闭失败']} 笔（钱没付出去，不算）",
          f"- 不计入消费：{sk['不计入消费']} 笔，{fmt(sk_amt['不计入消费'])} 元（信用卡还款、余额宝 / 零钱通、理财、充值提现、不计收支）",
          f"- 银行卡和支付宝 / 微信重复的同一笔：{n_dup_cross} 笔，{fmt(amt_dup_cross)} 元（只算一次）",
          f"- 几份账单重叠的重复行：{n_reimport} 笔",
          f"- 退款：冲抵了 {len(refunded)} 笔原来的支出，共退回 {fmt(sum((t.refunded for t in refunded), ZERO))} 元"
          + (f"；另有 {len(unmatched)} 笔退款没找到原来那笔，没算进收入" if unmatched else ""), ""]
    total = sum((t.net for t in spend), ZERO)
    inc = sum((t.amount for t in income), ZERO)
    # 按实际天数折算，不按出现了几个自然月算（10-06 到 11-06 是一个月，不是两个月）
    days = (d1 - d0).days + 1
    avg = ([[f"平均每月支出（共 {days} 天，按 30 天折算）", fmt((total * 30 / D(days)).quantize(CENT, ROUND_HALF_UP))]]
           if days >= 28 else [])
    L += ["## 收支总览", "", _table(["项目", "金额（元）"], [
        ["支出合计（扣掉退款）", fmt(total)], ["收入合计", fmt(inc)], ["收入减支出", fmt(inc - total)]] + avg), "",
          "收入只算账单里有的那部分（工资卡不在里面的话收入会偏少）。"
          + ("" if avg else "账单不到 28 天，不算每月平均。"), ""]
    cats = defaultdict(lambda: ZERO)
    cnt = Counter()
    cm = defaultdict(lambda: ZERO)
    for t in spend:
        cats[t.cat] += t.net
        cnt[t.cat] += 1
        cm[(t.cat, t.d.strftime("%Y-%m"))] += t.net
    order = sorted(cats, key=lambda c: -cats[c])
    L += ["## 分类占比", "", _table(["分类", "金额（元）", "占支出", "笔数"],
                                 [[c, fmt(cats[c]), f"{cats[c] / total * 100:.1f}%" if total else "-", cnt[c]]
                                  for c in order]), ""]
    if len(months) > 1:
        L += ["## 按月 × 分类（元）", "", _table(["分类"] + [m[2:] for m in months] + ["合计"],
                                            [[c] + [fmt(cm[(c, m)]) if cm[(c, m)] else "" for m in months]
                                             + [fmt(cats[c])] for c in order]
                                            + [["**每月合计**"] + [fmt(sum((cm[(c, m)] for c in order), ZERO))
                                                               for m in months] + [fmt(total)]]), ""]
        partial = [m for m, cut in ((months[0], months[0] == d0.strftime("%Y-%m") and d0.day != 1),
                                    (months[-1], months[-1] == d1.strftime("%Y-%m")
                                     and (d1 + _dt.timedelta(days=1)).month == d1.month)) if cut]
        if partial:
            L += [f"{'、'.join(m[2:] for m in partial)} 不是整月（账单从 {d0} 到 {d1}），和别的月份比时注意。", ""]
    mer = defaultdict(lambda: ZERO)
    mcnt = Counter()
    mcat = {}
    for t in spend:
        k = _sub_name(t)
        mer[k] += t.net
        mcnt[k] += 1
        mcat[k] = t.cat
    top = sorted(mer, key=lambda k: -mer[k])[:15]
    L += ["## 花钱最多的商户（前 15）", "", _table(["对方", "分类", "笔数", "金额（元）"],
                                           [[k, mcat[k], mcnt[k], fmt(mer[k])] for k in top]), ""]
    L += ["## 疑似订阅 / 定期扣款", ""]
    if subs:
        L += [_table(["名称", "周期", "每次", "扣了几次", "合计", "一年大约", "最近一次", "下次大概", "从哪扣", "状态"],
                     [[s["name"], s["period"], fmt(s["each"]), s["count"], fmt(s["total"]),
                       fmt(s["per_year"]) if s["per_year"] is not None else "-", s["last"], s["next"] or "-",
                       f"{s['src']} · {s['method']}", s["state"]] for s in subs]), "",
              f"一年大约合计：{fmt(sum((s['per_year'] or ZERO) for s in subs if s['state'] != '可能已停（很久没扣了）'))} 元"
              "（只算扣过几次、间隔规律的，和包年的；只扣过 1 次、间隔不规律、可能已停的不算）。"
              "都是按扣款规律推测的，请用户自己核对还用不用。", ""]
    else:
        L += ["没发现。", ""]
    L += ["## 疑似重复扣费", ""]
    if dups:
        L += [_table(["对方", "金额", "第一笔", "第二笔", "来源"],
                     [[_sub_name(x), fmt(x.amount), f"{x.d} {x.tm}", f"{y.d} {y.tm}",
                       KIND_LABEL[x.kind] if x.kind == y.kind else f"{KIND_LABEL[x.kind]}、{KIND_LABEL[y.kind]}"]
                      for x, y in dups]), "",
              "同一商户、同一金额、10 分钟内（没有时间的按同一天）两笔都成功、都没退款。也可能是真买了两次，请用户核对。"
              + ("来源写了两个的，是在两个平台各付了一笔（比如第一次像是没付成功，又换了一种方式付）。"
                 if any(x.kind != y.kind for x, y in dups) else ""), ""]
    else:
        L += ["没发现。", ""]
    L += ["## 退款超过 7 天还没到账", ""]
    L += ([_table(["对方", "金额", "日期", "状态"], [[_sub_name(t), fmt(t.amount), t.d, _n(t.status)] for t in pend]), ""]
          if pend else ["没发现。", ""])
    fees = [t for t in spend if t.cat == "手续费利息"]
    L += ["## 手续费、利息、年费、滞纳金", ""]
    L += ([_table(["日期", "对方", "说明", "金额"], [[t.d, t.shown_party, _cut(t.shown_item, 30), fmt(t.net)] for t in fees]),
           "", f"合计 {fmt(sum((t.net for t in fees), ZERO))} 元。", ""] if fees else ["没发现。", ""])
    big = sorted((t for t in spend if t.net >= D(str(a.big))), key=lambda t: -t.net)[:15]
    L += [f"## 大额支出（{fmt(a.big)} 元以上，前 15）", ""]
    L += ([_table(["日期", "对方", "说明", "分类", "金额"],
                  [[t.d, t.shown_party, _cut(t.shown_item, 30), t.cat, fmt(t.net)] for t in big]), ""]
          if big else ["没有。", ""])
    other = defaultdict(lambda: ZERO)
    ocnt = Counter()
    for t in spend:
        if t.cat == "其他":
            k = _sub_name(t)
            other[k] += t.net
            ocnt[k] += 1
    if other:
        L += ["## 没认出分类的（按金额前 20）", "",
              _table(["对方 / 说明", "笔数", "金额（元）"],
                     [[k, ocnt[k], fmt(other[k])] for k in sorted(other, key=lambda k: -other[k])[:20]]), "",
              "问用户这些是什么，把「关键词: 分类」写进分类规则文件，加 --rules 再跑一次（写法见 references/分类规则.md）。", ""]
    L += ["## 文件", "", f"- {DETAIL}：每一笔的分类、是否计入、备注（已打码）；要核对某几笔用 find 命令",
          f"- {SUBS}：上面订阅表的明细", f"- {MAP_NAME}：代号对应的真名，只给用户本人看，不要读", "",
          _disclaimer(), ""]
    return "\n".join(L)

# ================================================================ find


def cmd_find(a) -> int:
    p = Path(a.dir).expanduser() / DETAIL
    if not p.exists():
        print(f"找不到 {p}，先运行 scan")
        return 1
    kw = _n(a.keyword).lower()
    rows = []
    with p.open(encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            if a.month and not r["日期"].startswith(a.month):
                continue
            if kw and kw not in _n(" ".join([r["对方"], r["说明"], r["分类"], r["备注"], r["支付方式"]])).lower():
                continue
            rows.append(r)
    if not rows:
        print("没找到。")
        return 0
    cols = ["日期", "时间", "来源", "收/支", "金额", "已退款", "分类", "是否计入", "对方", "说明", "备注"]
    print(_table(cols, [[r[c] for c in cols] for r in rows[:50]]))
    s = sum((D(r["计入金额"]) for r in rows if r["收/支"] == "支出"), ZERO)
    print(f"\n共 {len(rows)} 笔" + ("（只列前 50 笔）" if len(rows) > 50 else "") + f"，计入的支出合计 {fmt(s)} 元")
    return 0

# ================================================================ 贷款


def r2(x) -> float:
    return float(D(repr(float(x))).quantize(CENT, ROUND_HALF_UP))


def annuity(B: float, r: float, m: int) -> float:
    if m <= 0:
        return 0.0
    if r == 0:
        return r2(B / m)
    q = (1 + r) ** m
    return r2(B * r * q / (q - 1))


def schedule(B: float, r: float, m: int, method: str, pay: float | None = None, prin: float | None = None):
    rows, bal = [], r2(B)
    if method == "等额本息":
        M = pay if pay is not None else annuity(B, r, m)
    else:
        p0 = prin if prin is not None else r2(B / m)
    k = 0
    while bal > 0.004 and k < 1200:
        k += 1
        it = r2(bal * r)
        if method == "等额本息":
            p = bal if (k >= m or M - it >= bal) else r2(M - it)
        else:
            p = bal if (k >= m or p0 >= bal) else p0
        if p <= 0:
            raise SystemExit("月供还不够付利息，检查一下利率和月供")
        bal = r2(bal - p)
        rows.append((k, r2(p + it), p, it, bal))
    return rows


def shorten_months(B: float, r: float, M: float, method: str, p0: float) -> int:
    if method == "等额本金":
        return math.ceil(B / p0 - 1e-9)
    if r == 0:
        return math.ceil(B / M - 1e-9)
    x = 1 - B * r / M
    if x <= 0:
        raise SystemExit("月供不够付利息")
    return math.ceil(-math.log(x) / math.log(1 + r) - 1e-9)


def _months_between(start: str, today: _dt.date) -> int:
    y, m = (int(x) for x in start.split("-")[:2])
    return (today.year - y) * 12 + today.month - m


def _add_months(start: str, k: int) -> str:
    y, m = (int(x) for x in start.split("-")[:2])
    t = y * 12 + m - 1 + k
    return f"{t // 12}-{t % 12 + 1:02d}"


def _fee(spec, prepay: float) -> float:
    if spec in (None, "", "0"):
        return 0.0
    s = _n(spec).strip()
    if s.endswith("%"):
        return r2(prepay * float(s[:-1]) / 100)
    return r2(float(s))


def loan_one(L: dict, today: _dt.date):
    name = L.get("name") or "贷款"
    method = L.get("method") or "等额本息"
    if method not in ("等额本息", "等额本金"):
        raise SystemExit(f"{name}：还款方式只认「等额本息」或「等额本金」")
    rate = float(L["rate"])
    r = rate / 1200
    notes = []
    start = L.get("start")
    if L.get("balance") is not None:
        P = float(L["balance"])
        n = int(L.get("left") or 0)
        if n <= 0:
            raise SystemExit(f"{name}：给了剩余本金，还要给剩余期数 --left")
        paid, base_from_balance = 0, True
    else:
        P = float(L["principal"])
        n = int(L.get("months") or 0) or int(round(float(L.get("years") or 0) * 12))
        if n <= 0:
            raise SystemExit(f"{name}：要给期限 --years 或 --months")
        base_from_balance = False
        if L.get("paid") is not None:
            paid = int(L["paid"])
        elif start:
            paid = max(0, min(n, _months_between(start, today)))
            notes.append(f"首次还款 {start}，按到上个月为止已还 {paid} 期算；不对就用 --paid 指定")
        else:
            paid = 0
    full = schedule(P, r, n, method)
    if paid >= len(full):
        raise SystemExit(f"{name}：已还 {paid} 期，已经还完了")
    B = full[paid - 1][4] if paid else r2(P)
    rest = full[paid:]
    m = len(rest)
    I0 = r2(sum(x[3] for x in rest))
    cur = rest[0][1]
    p0 = full[0][2] if method == "等额本金" else 0.0
    res = {"name": name, "method": method, "rate": rate, "P": P, "n": n, "paid": paid, "B": B, "m": m, "I0": I0,
           "cur": cur, "last": rest[-1][1], "total_I": r2(sum(x[3] for x in full)), "from_balance": base_from_balance,
           "start": start, "notes": notes, "plans": {"不提前还": rest}, "schemes": []}
    X = float(L.get("prepay") or 0)
    if X > 0:
        if X >= B:
            fee = _fee(L.get("fee"), B)
            res["schemes"].append({"how": "一次还清", "pay": 0, "m": 0, "I": 0.0, "save": I0, "fee": fee,
                                   "net": r2(I0 - fee), "rows": []})
        else:
            B2 = r2(B - X)
            fee = _fee(L.get("fee"), X)
            mode = L.get("mode") or "both"
            if mode in ("both", "shorten"):
                if method == "等额本息":
                    m2 = shorten_months(B2, r, cur, method, p0)
                    rows = schedule(B2, r, m2, method)
                else:
                    m2 = shorten_months(B2, r, cur, method, p0)
                    rows = schedule(B2, r, m2, method, prin=p0)
                I1 = r2(sum(x[3] for x in rows))
                res["schemes"].append({"how": "月供基本不变、缩短年限", "pay": rows[0][1], "m": len(rows), "I": I1,
                                       "save": r2(I0 - I1), "fee": fee, "net": r2(I0 - I1 - fee), "rows": rows})
                res["plans"]["缩短年限"] = rows
            if mode in ("both", "reduce"):
                rows = schedule(B2, r, m, method)
                I1 = r2(sum(x[3] for x in rows))
                res["schemes"].append({"how": "期数不变、减少月供", "pay": rows[0][1], "m": len(rows), "I": I1,
                                       "save": r2(I0 - I1), "fee": fee, "net": r2(I0 - I1 - fee), "rows": rows})
                res["plans"]["减少月供"] = rows
        res["prepay"] = X
    return res


def _yrs(m: int) -> str:
    y, k = divmod(m, 12)
    return " ".join(x for x in (f"{y} 年" if y else "", f"{k} 个月" if k else "") if x) or "0 个月"


def loan_md(results, today) -> str:
    L = ["# 贷款计算", "",
         f"利率来源：你提供的数字；计算日期：{today}。按当前利率一直不变计算，浮动利率（LPR）调整后月供和利息都会变。",
         "每期利息按剩余本金 × 月利率、四舍五入到分，和银行的结果可能差几分到几元，以银行的还款计划为准。", ""]
    for x in results:
        L += [f"## {x['name']}", ""]
        rows = [["还款方式", x["method"]], ["年利率", f"{x['rate']:.2f}%"]]
        if x["from_balance"]:
            rows += [["剩余本金", f"{fmt(x['B'])} 元"], ["剩余期数", f"{x['m']} 期（{_yrs(x['m'])}）"]]
        else:
            rows += [["贷款本金", f"{fmt(x['P'])} 元"], ["期限", f"{x['n']} 期（{_yrs(x['n'])}）"],
                     ["已还", f"{x['paid']} 期"], ["剩余本金", f"{fmt(x['B'])} 元"],
                     ["剩余期数", f"{x['m']} 期（{_yrs(x['m'])}）"],
                     ["整笔贷款的总利息（不提前还）", f"{fmt(x['total_I'])} 元"]]
        rows += [["当前月供", f"{fmt(x['cur'])} 元" + ("（等额本金每月递减，最后一期 " + fmt(x["last"]) + " 元）"
                                                 if x["method"] == "等额本金" else "")],
                 ["剩余还要付的利息（不提前还）", f"{fmt(x['I0'])} 元"]]
        L += [_table(["项目", "数字"], rows), ""]
        L += [f"- {n}" for n in x["notes"]]
        if x["schemes"]:
            L += ["", f"### 提前还 {fmt(x['prepay'])} 元", ""]
            L += [_table(["方式", "新月供（元）", "剩余期数", "剩余利息（元）", "少付利息（元）", "违约金（元）", "扣掉违约金后少付（元）"],
                         [[s["how"], fmt(s["pay"]), f"{s['m']} 期（{_yrs(s['m'])}）", fmt(s["I"]), fmt(s["save"]),
                           fmt(s["fee"]), fmt(s["net"])] for s in x["schemes"]]), ""]
            if x["method"] == "等额本金":
                L += ["等额本金的「新月供」是提前还款后第一期的金额，之后每月递减。", ""]
            L += ["两种方式少付的利息不一样，每月要拿出的钱也不一样；选哪种看你自己的现金流和打算，这里只列数字。",
                  "提前还款要不要预约、有没有违约金、能选哪种方式，以贷款合同和银行的规定为准。", ""]
        L += [""]
    if len(results) > 1:
        L += ["## 合计", "", _table(["项目", "数字"], [
            ["当前每月合计月供", f"{fmt(sum(x['cur'] for x in results))} 元"],
            ["剩余利息合计（不提前还）", f"{fmt(sum(x['I0'] for x in results))} 元"]]), ""]
    L += ["还款计划明细在「还款计划.csv」。", "", _disclaimer()]
    return "\n".join(L) + "\n"


def cmd_loan(a) -> int:
    today = _dt.date.today()
    if a.json:
        data = json.loads(Path(a.json).expanduser().read_text(encoding="utf-8-sig"))
        loans = data.get("贷款") or data.get("loans") if isinstance(data, dict) else data
        if not isinstance(loans, list) or not loans:
            raise SystemExit("贷款.json 里要有一个列表，见 SKILL.md 的写法")
        zh = {"名称": "name", "本金": "principal", "剩余本金": "balance", "剩余期数": "left", "年利率": "rate",
              "年限": "years", "期数": "months", "还款方式": "method", "首次还款": "start", "已还期数": "paid",
              "提前还款": "prepay", "方式": "mode", "违约金": "fee"}
        loans = [{zh.get(k, k): v for k, v in L.items()} for L in loans]
    else:
        if a.rate is None or (a.principal is None and a.balance is None):
            raise SystemExit("至少要给 --rate 和 --principal（或 --balance + --left）")
        loans = [{"name": a.name, "principal": a.principal, "balance": a.balance, "left": a.left, "rate": a.rate,
                  "years": a.years, "months": a.months, "method": a.method, "start": a.start, "paid": a.paid,
                  "prepay": a.prepay, "mode": a.mode, "fee": a.fee}]
    for L in loans:
        if L.get("mode") in ("缩短年限", "缩短期限"):
            L["mode"] = "shorten"
        elif L.get("mode") in ("减少月供",):
            L["mode"] = "reduce"
    results = [loan_one(L, today) for L in loans]
    out = Path(a.out).expanduser()
    out.mkdir(parents=True, exist_ok=True)
    (out / "贷款计算.md").write_text(loan_md(results, today), encoding="utf-8")
    with (out / "还款计划.csv").open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["贷款", "方案", "第几期（从现在算）", "月份", "月供", "本金", "利息", "剩余本金"])
        for x in results:
            for plan, rows in x["plans"].items():
                for k, pay, p, it, bal in rows:
                    month = _add_months(x["start"], x["paid"] + k - 1) if x["start"] else ""
                    w.writerow([x["name"], plan, k, month, f"{pay:.2f}", f"{p:.2f}", f"{it:.2f}", f"{bal:.2f}"])
    for x in results:
        print(f"{x['name']}：{x['method']}，年利率 {x['rate']:.2f}%，剩余本金 {fmt(x['B'])} 元，剩余 {x['m']} 期，"
              f"当前月供 {fmt(x['cur'])} 元，剩余利息 {fmt(x['I0'])} 元")
        for s in x["schemes"]:
            print(f"  提前还 {fmt(x['prepay'])}·{s['how']}：月供 {fmt(s['pay'])}，剩 {s['m']} 期，少付利息 {fmt(s['save'])}，"
                  f"违约金 {fmt(s['fee'])}，实际少付 {fmt(s['net'])}")
    print(f"写到：{out / '贷款计算.md'}、{out / '还款计划.csv'}")
    print("按当前利率不变计算；只列数字，不判断该不该提前还。")
    return 0

# ================================================================ 分期实际年化


def irr_monthly(received: float, pays: list[float]) -> float:
    def npv(i):
        return sum(p / (1 + i) ** (k + 1) for k, p in enumerate(pays)) - received
    lo, hi = 0.0, 1.0
    if npv(lo) <= 0:
        return 0.0
    for _ in range(200):
        mid = (lo + hi) / 2
        if npv(mid) > 0:
            lo = mid
        else:
            hi = mid
    return (lo + hi) / 2


def cmd_apr(a) -> int:
    P, n = float(a.principal), int(a.months)
    if a.payment is not None:
        pays = [float(a.payment)] * n
        how = f"每期还 {fmt(a.payment)} 元"
    elif a.fee_rate is not None:
        fee = P * float(a.fee_rate) / 100
        pays = [P / n + fee] * n
        how = f"每期手续费 {a.fee_rate}%（{fmt(fee)} 元）"
    elif a.total_fee is not None:
        pays = [(P + float(a.total_fee)) / n] * n
        how = f"总手续费 {fmt(a.total_fee)} 元，平摊到每期"
    else:
        raise SystemExit("要给 --fee-rate（每期手续费率 %）、--total-fee（总手续费）或 --payment（每期还款）其中一个")
    received = P - float(a.upfront_fee or 0)
    i = irr_monthly(received, pays)
    total = sum(pays) + float(a.upfront_fee or 0)
    cost = total - P
    nominal, eff = i * 12 * 100, ((1 + i) ** 12 - 1) * 100
    head = cost / P / n * 12 * 100
    print(f"分期 {fmt(P)} 元，{n} 期，{how}" + (f"，另一次性扣 {fmt(a.upfront_fee)} 元" if a.upfront_fee else ""))
    print(f"每期还 {fmt(pays[0])} 元，一共还 {fmt(total)} 元，多付 {fmt(cost)} 元")
    print(f"看起来的费率：每年约 {head:.2f}%（多付的钱 ÷ 本金 ÷ 年数）")
    print(f"实际年化（内部收益率法，按月）：约 {nominal:.2f}%；按复利折算约 {eff:.2f}%")
    print("实际年化比看起来高，是因为本金每月都在还，后面借的钱越来越少，手续费却一直按全额收。")
    return 0

# ================================================================ doctor / main


def cmd_doctor(_a) -> int:
    ok = True
    for mod, why in (("openpyxl", "读 xlsx 账单"), ("xlrd", "读银行的 .xls 账单")):
        try:
            m = __import__(mod)
            print(f"✓ {mod} {getattr(m, '__version__', '')}（{why}）")
        except ImportError:
            print(f"✗ 缺 {mod}（{why}）")
            ok = False
    print(f"✓ zy_privacy（本机打码）")
    print("全部就绪" if ok else "有缺的：重新运行一次 <运行> 会自动安装 requirements.txt 里的包")
    return 0 if ok else 1


def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(description="账单体检与还贷计算", formatter_class=argparse.RawDescriptionHelpFormatter,
                                 epilog=__doc__)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("scan", help="读账单，分类统计，找订阅和重复扣费")
    p.add_argument("paths", nargs="+")
    p.add_argument("--out", default="账单体检")
    p.add_argument("--from", dest="date_from")
    p.add_argument("--to", dest="date_to")
    p.add_argument("--rules")
    p.add_argument("--big", type=float, default=2000)
    p = sub.add_parser("find", help="在流水明细里查几笔")
    p.add_argument("--keyword", default="")
    p.add_argument("--month")
    p.add_argument("--dir", default="账单体检")
    p = sub.add_parser("loan", help="房贷、车贷月供和提前还款")
    p.add_argument("--json")
    p.add_argument("--name", default="贷款")
    p.add_argument("--principal", type=float)
    p.add_argument("--balance", type=float)
    p.add_argument("--left", type=int)
    p.add_argument("--rate", type=float, help="年利率，单位 %%，例如 3.1")
    p.add_argument("--years", type=float)
    p.add_argument("--months", type=int)
    p.add_argument("--method", default="等额本息", choices=["等额本息", "等额本金"])
    p.add_argument("--start", help="首次还款月份，例如 2024-03")
    p.add_argument("--paid", type=int, help="已还期数")
    p.add_argument("--prepay", type=float)
    p.add_argument("--mode", default="both", choices=["both", "shorten", "reduce"])
    p.add_argument("--fee", help="违约金：1%% 表示提前还款额的 1%%，3000 表示 3000 元")
    p.add_argument("--out", default="贷款计算")
    p = sub.add_parser("apr", help="分期的实际年化")
    p.add_argument("--principal", type=float, required=True)
    p.add_argument("--months", type=int, required=True)
    p.add_argument("--fee-rate", type=float, help="每期手续费率 %%")
    p.add_argument("--total-fee", type=float)
    p.add_argument("--payment", type=float)
    p.add_argument("--upfront-fee", type=float, default=0)
    sub.add_parser("doctor")
    a = ap.parse_args(argv)
    return {"scan": cmd_scan, "find": cmd_find, "loan": cmd_loan, "apr": cmd_apr, "doctor": cmd_doctor}[a.cmd](a)


if __name__ == "__main__":
    sys.exit(main())
