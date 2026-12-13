"""小商户工具的计算和核对：价目表、优惠和毛利、节日和星期、要发出去的文字、海报文件夹。

数字（价格、折扣、毛利、日期和星期）都在这里算；AI 只写文字。除读 xlsx 用 openpyxl 外只用标准库。
"""
from __future__ import annotations

import csv
import datetime as dt
import difflib
import io
import json
import re
from dataclasses import dataclass, field
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

HERE = Path(__file__).resolve().parent
ASSETS = HERE.parent / "assets"
LAWS = HERE / "zy_laws.md"
WEEK = "一二三四五六日"
SHOP_DIR = "小店"
SHOP_MD = "店铺.md"
MENU_NAMES = ("价目表.xlsx", "价目表.csv")


class UserError(Exception):
    pass


# ---------------------------------------------------------------- 钱

def D(x) -> Decimal:
    return x if isinstance(x, Decimal) else Decimal(str(x))


def q2(x) -> Decimal:
    return D(x).quantize(Decimal("0.01"), ROUND_HALF_UP)


def money(x) -> str:
    s = f"{q2(x):.2f}"
    return s[:-3] if s.endswith(".00") else s


def zhe(pay, total) -> str:
    """实付占原价的比例写成「几折」，保留两位小数。"""
    if not total:
        return "—"
    r = q2(D(pay) / D(total) * 10)
    return f"{r.normalize():f} 折" if r < 10 else "不打折"


# ---------------------------------------------------------------- 店铺.md

SHOP_FIELDS = ("店名", "品类", "地址", "营业时间", "电话", "特色", "不想说的话")
SHOP_TEMPLATE = """# 店铺

<!--
每项一行，写成「- 项：内容」；不要的项整行删掉。
这里写的都是事实：文案、海报、差评回复只用这里和价目表里有的信息，没写的不编。
  品类：如 面馆 / 奶茶 / 理发 / 美甲 / 洗衣
  特色：真实的特色，写具体，如「每天现熬 6 小时骨汤」「做了 12 年」；数字要真
  不想说的话：如 不说「最」「第一」，不提隔壁店；check 会把这里写的说法当成不能用的
-->

- 店名：{name}
- 品类：【待填写：如 面馆 / 奶茶 / 理发】
- 地址：【待填写：门牌地址，海报和朋友圈会用】
- 营业时间：【待填写：如 每天 10:00-21:00，周一休息】
- 电话：【待填写：店里对外的电话；不想公开就删掉这一行】
- 特色：【待填写：真实的特色，写具体】
- 不想说的话：
"""


def strip_comments(s: str) -> str:
    return re.sub(r"<!--.*?-->", "", s, flags=re.S)


def placeholders(s: str) -> list[str]:
    return re.findall(r"【待填写[^】]*】", s)


def parse_shop(md: str) -> dict:
    out = {k: "" for k in SHOP_FIELDS}
    for ln in strip_comments(md).splitlines():
        m = re.match(r"\s*[-*]\s*([^：:]{1,8})[：:]\s*(.*)$", ln)
        if m and m.group(1).strip() in out:
            v = m.group(2).strip()
            out[m.group(1).strip()] = "" if placeholders(v) else v
    return out


def banned_phrases(shop: dict) -> list[str]:
    s = shop.get("不想说的话", "")
    quoted = re.findall(r"[「“\"『]([^」”\"』]{1,12})[」”\"』]", s)
    if quoted:
        return quoted
    parts = [re.sub(r"^(?:不说|不写|不提|不用|别说|不要)", "", p).strip() for p in re.split(r"[、，,；;/\s]+", s)]
    return [p for p in parts if 1 <= len(p) <= 12]


def resolve_shop(arg: str | None) -> Path:
    """店铺文件夹：给路径、店铺.md 的路径，或 小店/ 下的店名。"""
    if not arg:
        here = Path.cwd()
        if (here / SHOP_MD).is_file():
            return here
        shops = sorted(d for d in (here / SHOP_DIR).glob("*") if (d / SHOP_MD).is_file()) if (here / SHOP_DIR).is_dir() else []
        if len(shops) == 1:
            return shops[0]
        raise UserError("没说是哪家店：写店铺文件夹（如 小店/老王面馆）" + (f"；现有：{'、'.join(s.name for s in shops)}" if shops else "；还没有就先运行 new 店名"))
    p = Path(arg).expanduser()
    if p.is_file():
        p = p.parent
    if p.is_dir():
        return p.resolve()
    q = Path.cwd() / SHOP_DIR / arg
    if q.is_dir():
        return q.resolve()
    raise UserError(f"找不到店铺文件夹：{arg}（先运行 new 店名）")


def read_shop(folder: Path | None) -> dict:
    if folder and (folder / SHOP_MD).is_file():
        return parse_shop((folder / SHOP_MD).read_text(encoding="utf-8-sig"))
    return {k: "" for k in SHOP_FIELDS}


def find_menu(folder: Path | None) -> Path | None:
    have = [folder / n for n in MENU_NAMES if folder and (folder / n).is_file()]
    if len(have) > 1:
        raise UserError(f"{folder.name} 里同时有 价目表.xlsx 和 价目表.csv，不知道用哪个：留一个，另一个删掉或改名")
    return have[0] if have else None


def write_menu_csv(path: Path) -> None:
    path.write_text(",".join(HEADERS) + "\n", encoding="utf-8-sig")


# ---------------------------------------------------------------- 价目表

COLS = {
    "分类": ("分类", "类别", "类目", "大类"),
    "品名": ("品名", "名称", "菜名", "项目", "商品", "服务", "品项"),
    "规格或单位": ("规格或单位", "规格", "单位", "份量", "规格/单位"),
    "价格": ("价格", "售价", "现价", "单价", "价钱", "价格（元）", "价格(元)"),
    "原价": ("原价", "划线价", "原价（元）", "原价(元)"),
    "成本": ("成本", "进价", "成本价", "成本（元）", "成本(元)"),
    "标记": ("标记", "标签"),
    "备注": ("备注", "说明"),
}
REQUIRED = ("分类", "品名", "规格或单位", "价格")
HEADERS = tuple(COLS)
TIME_PRICE = re.compile(r"时价|面议|询价|电询|另议|按市价|市价")


@dataclass
class Item:
    row: int
    cat: str
    name: str
    unit: str
    price_raw: str
    price: Decimal | None
    orig: Decimal | None
    cost: Decimal | None
    tags: list[str]
    note: str
    orig_raw: str = ""
    cost_raw: str = ""

    @property
    def label(self) -> str:
        return f"{self.name}（{self.unit}）" if self.unit else self.name

    @property
    def sold_out(self) -> bool:
        return "售罄" in self.tags


@dataclass
class Menu:
    path: Path
    items: list[Item]
    ignored: list[str] = field(default_factory=list)


def _cell(v) -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, int):
        return str(v)
    if isinstance(v, float):
        return f"{v:.4f}".rstrip("0").rstrip(".")
    if isinstance(v, (dt.datetime, dt.date)):
        return v.isoformat()[:10]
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
            raise UserError(f"{path.name} 打不开（{type(e).__name__}）：是不是正在 Excel 里编辑、或者不是 xlsx 文件") from None
        ws = wb["价目表"] if "价目表" in wb.sheetnames else wb.worksheets[0]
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
    raise UserError(f"价目表要是 xlsx 或 csv（现在是 {path.suffix or '没有扩展名'}）")


def parse_money(s: str) -> tuple[Decimal | None, str]:
    """返回 (数值, 问题)。问题：'' 正常；empty 空；multi 一格写了几个价；text 不是数字；decimals 小数超过两位。"""
    t = (s or "").replace(",", "").replace("，", "").strip()
    if not t:
        return None, "empty"
    if len(re.findall(r"\d+(?:\.\d+)?", t)) > 1:
        return None, "multi"
    t = re.sub(r"^(?:¥|￥|RMB|rmb)\s*", "", t)
    t = re.sub(r"\s*(?:元|块)?\s*(?:/\s*\S{1,4})?$", "", t)
    if re.fullmatch(r"\d+(?:\.\d+)?", t):
        if "." in t and len(t.split(".")[1]) > 2:
            return Decimal(t), "decimals"
        return Decimal(t), ""
    return None, "text"


def read_menu(path: Path) -> Menu:
    path = Path(path).expanduser()
    if not path.is_file():
        raise UserError(f"找不到价目表：{path}")
    rows = _rows(path)
    alias = {a: k for k, al in COLS.items() for a in al}
    head = None
    for i, (rn, cells) in enumerate(rows[:10]):
        keys = [alias.get(re.sub(r"\s+", "", c)) for c in cells]
        if "品名" in keys and "价格" in keys:
            head = (i, keys, cells)
            break
    if head is None:
        raise UserError(f"{path.name} 前 10 行里没找到表头：第一行要写 {'、'.join(HEADERS)}（前四列必填）")
    hi, keys, cells = head
    missing = [k for k in REQUIRED if k not in keys]
    if missing:
        raise UserError(f"{path.name} 缺这几列：{'、'.join(missing)}。表头要有 {'、'.join(REQUIRED)}，"
                        f"可选 {'、'.join(k for k in HEADERS if k not in REQUIRED)}")
    ignored = [c for c, k in zip(cells, keys) if c and not k]
    idx = {}
    for j, k in enumerate(keys):
        if k and k not in idx:
            idx[k] = j
    items = []
    for rn, r in rows[hi + 1:]:
        get = lambda k: r[idx[k]].strip() if k in idx and idx[k] < len(r) and r[idx[k]] else ""  # noqa: E731
        vals = {k: get(k) for k in HEADERS}
        if not any(vals.values()):
            continue
        price, _ = parse_money(vals["价格"])
        orig, _ = parse_money(vals["原价"])
        cost, _ = parse_money(vals["成本"])
        tags = [t for t in re.split(r"[、，,；;/\s]+", vals["标记"]) if t]
        items.append(Item(rn, vals["分类"], vals["品名"], vals["规格或单位"], vals["价格"], price, orig, cost, tags,
                          vals["备注"], vals["原价"], vals["成本"]))
    return Menu(path, items, ignored)


def validate(menu: Menu) -> tuple[list[tuple[str, str, str]], list[str]]:
    """返回 (问题 [(级别, 位置, 说明)], 要本人确认的)。级别 ✗ / ⚠ / ·。"""
    import zy_life
    out, ask = [], []
    add = lambda *x: out.append(x)  # noqa: E731
    if not menu.items:
        add("✗", "价目表", "表头下面一行东西都没有")
    if menu.ignored:
        add("·", "表头", f"这几列不认识，没用上：{'、'.join(menu.ignored)}")
    seen: dict[tuple[str, str], int] = {}
    has_orig = []
    for it in menu.items:
        w = f"第 {it.row} 行" + (f" {it.name}" if it.name else "")
        miss = [k for k, v in (("分类", it.cat), ("品名", it.name), ("规格或单位", it.unit), ("价格", it.price_raw)) if not v]
        if miss:
            add("✗", w, f"没写{'、'.join(miss)}（明码标价要写清品名、规格或单位、价格）")
        if it.price_raw:
            _, prob = parse_money(it.price_raw)
            if TIME_PRICE.search(it.price_raw):
                add("⚠", w, f"价格写的是「{it.price_raw}」：明码标价要写清价格。每天变价的写计价单位（如 元/斤），"
                    "当天价格写在店里的小黑板上；价目表上能定的就写数字")
            elif prob == "multi":
                add("✗", w, f"价格「{it.price_raw}」一格里有几个价：大中小杯这类一个规格写一行")
            elif prob == "text":
                add("✗", w, f"价格「{it.price_raw}」不是数字：写成 28 或 28.5")
            elif prob == "decimals":
                add("✗", w, f"价格「{it.price_raw}」小数超过两位")
            elif it.price is not None and it.price == 0:
                add("⚠", w, "价格是 0：免费送的请在备注写「赠送」，不然看的人会以为没填")
        if it.orig_raw:
            if it.orig is None:
                add("✗", w, f"原价「{it.orig_raw}」不是数字")
            elif it.price is not None and it.orig <= it.price:
                add("✗", w, f"原价 {money(it.orig)} 不比价格 {money(it.price)} 高：原价要比现价高，不然删掉原价")
            else:
                has_orig.append(it)
        if it.cost_raw:
            if it.cost is None:
                add("✗", w, f"成本「{it.cost_raw}」不是数字")
            elif it.price is not None and it.cost > it.price:
                add("⚠", w, f"成本 {money(it.cost)} 比价格 {money(it.price)} 高，每卖一份亏 {money(it.cost - it.price)} 元")
        if it.name:
            key = (it.name, it.unit)
            if key in seen:
                add("✗", w, f"和第 {seen[key]} 行重复（品名和规格都一样）：留一行；大小份不同就把规格写清楚")
            else:
                seen[key] = it.row
        text = " ".join([it.name, it.note, *it.tags]).strip()
        if text:
            done = set()
            for i in zy_life.check_text(text, "shop", [LAWS], for_sending=True):
                if i.kind in ("disclaimer", "volatile") or i.kind in done:
                    continue
                done.add(i.kind)
                add("✗", w, f"「{(i.word or i.snippet).strip()}」：{i.why}。{i.fix}")
    if has_orig:
        names = "、".join(i.label for i in has_orig[:6]) + ("等" if len(has_orig) > 6 else "")
        ask.append(f"写了原价的 {len(has_orig)} 样（{names}）：原价要是降价前 7 天内真实卖过的最低价。没按这个价卖过的「原价」属于虚构原价，"
                   "市场监管会罚（明码标价和禁止价格欺诈规定第十六、十九条）；拿不准就删掉原价那一格")
    return out, ask


def write_menu_template(path: Path) -> None:
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
    except ImportError:
        raise UserError("缺 openpyxl：用 <运行> 跑一次会自动装好 requirements.txt 里的包") from None
    wb = Workbook()
    ws = wb.active
    ws.title = "价目表"
    ws.append(list(HEADERS))
    widths = (10, 18, 12, 10, 10, 10, 12, 20)
    for j, (h, w) in enumerate(zip(HEADERS, widths), 1):
        c = ws.cell(1, j)
        c.font = Font(bold=True, color="FFFFFF" if h in REQUIRED else "333333")
        c.fill = PatternFill("solid", fgColor="B5452B" if h in REQUIRED else "EADFD3")
        c.alignment = Alignment(horizontal="center")
        ws.column_dimensions[c.column_letter].width = w
    ws.freeze_panes = "A2"
    tip = wb.create_sheet("怎么填")
    for ln in (
        "一行写一样东西。深色表头的四列必填：分类、品名、规格或单位、价格。",
        "分类：热菜、凉菜、主食、饮品；理发店写 剪发、烫染、护理。",
        "规格或单位：份、例、斤、杯、位、次；大中小杯写成三行，规格分别写 大杯、中杯、小杯。",
        "价格：只写数字，单位是元，如 28 或 28.5。",
        "原价：可以不写。写了就要比价格高，而且是降价前 7 天内真的按这个价卖过。",
        "成本：可以不写。只用来算毛利，不会印到菜单上。",
        "标记：招牌、辣、新品、售罄，几个就用顿号隔开。",
        "备注：如 含米饭、需预约。",
        "也可以用 CSV（另存为「CSV UTF-8」），表头一样。",
    ):
        tip.append([ln])
    tip.column_dimensions["A"].width = 90
    wb.save(path)


# ---------------------------------------------------------------- 点单：「牛肉面*2+卤蛋」

@dataclass
class Line:
    item: Item
    qty: int

    @property
    def amount(self) -> Decimal:
        return self.item.price * self.qty


def parse_order(spec: str, menu: Menu) -> list[Line]:
    out = []
    for part in [p.strip() for p in re.split(r"[+＋、，,]", spec or "") if p.strip()]:
        m = re.fullmatch(r"(.+?)\s*(?:[*×xX＊]\s*(\d+))?", part)
        name, qty = m.group(1).strip(), int(m.group(2) or 1)
        unit = ""
        mm = re.fullmatch(r"(.+?)\s*[（(]\s*(.+?)\s*[)）]", name)
        if mm:
            name, unit = mm.group(1), mm.group(2)
        cands = [i for i in menu.items if i.name == name]
        if unit:
            cands = [i for i in cands if i.unit == unit] or [i for i in cands if unit in i.unit]
        if not cands:
            near = difflib.get_close_matches(name, sorted({i.name for i in menu.items}), n=3, cutoff=0.4)
            raise UserError(f"价目表里没有「{name}{f'（{unit}）' if unit else ''}」" + (f"，是不是：{'、'.join(near)}" if near else ""))
        if len(cands) > 1:
            raise UserError(f"「{name}」有 {len(cands)} 种规格：{'、'.join(i.unit for i in cands)}；写成「{name}（{cands[0].unit}）」")
        it = cands[0]
        if it.price is None:
            raise UserError(f"「{it.label}」价目表上没有数字价格（写的是「{it.price_raw}」），算不了；先在价目表写上价格")
        if qty < 1:
            raise UserError(f"「{part}」的份数要是 1 以上")
        out.append(Line(it, qty))
    if not out:
        raise UserError("没写点了什么：写成「牛肉面*2+卤蛋」")
    return out


def order_text(lines: list[Line]) -> str:
    return "；".join(f"{l.item.label} {money(l.item.price)} × {l.qty} = {money(l.amount)}" for l in lines)


def cost_of(lines: list[Line]) -> tuple[Decimal | None, list[str]]:
    miss = [l.item.label for l in lines if l.item.cost is None]
    if miss:
        return None, miss
    return sum((l.item.cost * l.qty for l in lines), Decimal(0)), []


# ---------------------------------------------------------------- 优惠

@dataclass
class Rule:
    kind: str     # 满减 / 每满减 / 折扣 / 第二份 / 买送 / 立减 / 充送
    a: Decimal
    b: Decimal
    text: str

    @property
    def per_line(self) -> bool:
        return self.kind in ("第二份", "买送")


def _zhe_rate(n: str) -> Decimal:
    v = D(n)
    if v in (10, 100):
        raise UserError(f"「{n} 折」就是不打折")
    r = v / 10 if v < 10 else v / 100
    if not (0 < r < 1):
        raise UserError(f"「{n} 折」不对：写成 8.8 折、85 折这样")
    return r


def parse_rule(s: str) -> Rule:
    t = re.sub(r"\s+", "", s or "").replace("元", "").replace("块", "")
    m = re.fullmatch(r"(每)?满(\d+(?:\.\d+)?)减(\d+(?:\.\d+)?)", t)
    if m:
        a, b = D(m.group(2)), D(m.group(3))
        if not (0 < b < a):
            raise UserError(f"「{s}」：减的钱要比门槛小")
        return Rule("每满减" if m.group(1) else "满减", a, b, s)
    m = re.fullmatch(r"(?:全场|全单|会员|会员日|打)?(\d+(?:\.\d+)?)折", t)
    if m:
        return Rule("折扣", _zhe_rate(m.group(1)), D(0), s)
    m = re.fullmatch(r"第[2二](?:份|件|杯|个|位|碗)(?:半价|(\d+(?:\.\d+)?)折|(免费|0))", t)
    if m:
        rate = Decimal("0.5") if "半价" in t else (Decimal(0) if m.group(2) else _zhe_rate(m.group(1)))
        return Rule("第二份", rate, D(0), s)
    m = re.fullmatch(r"买(\d+)(?:份|件|杯|个|次)?送(\d+)(?:份|件|杯|个|次)?", t)
    if m:
        a, b = D(m.group(1)), D(m.group(2))
        if a < 1 or b < 1:
            raise UserError(f"「{s}」：买几送几要是 1 以上")
        return Rule("买送", a, b, s)
    m = re.fullmatch(r"(?:立减|直减|减)(\d+(?:\.\d+)?)", t)
    if m:
        return Rule("立减", D(m.group(1)), D(0), s)
    m = re.fullmatch(r"充(\d+(?:\.\d+)?)送(\d+(?:\.\d+)?)", t)
    if m:
        return Rule("充送", D(m.group(1)), D(m.group(2)), s)
    raise UserError(f"优惠「{s}」认不出来。能算的写法：满50减10、每满100减20、8.8折、第2份半价、第二份5折、买3送1、立减5、充500送100")


def describe_rule(r: Rule) -> list[str]:
    """不看点单，只说这个优惠折下来大约几折。"""
    if r.kind == "满减":
        rows = [f"消费 {money(x)} 元：实付 {money(x - r.b)}，{zhe(x - r.b, x)}" for x in (r.a, r.a * Decimal("1.5"), r.a * 2)]
        return [f"{r.text}：刚好满 {money(r.a)} 元时最划算，消费越多越接近原价；不满 {money(r.a)} 元不优惠", *rows]
    if r.kind == "每满减":
        rows = [f"消费 {money(x)} 元：减 {money((x // r.a) * r.b)}，{zhe(x - (x // r.a) * r.b, x)}" for x in (r.a, r.a * Decimal("1.5"), r.a * 2)]
        return [f"{r.text}：每满 {money(r.a)} 元减 {money(r.b)}，最多相当于 {zhe(r.a - r.b, r.a)}", *rows]
    if r.kind == "折扣":
        return [f"{r.text}：实付是原价的 {money(r.a * 100)}%"]
    if r.kind == "第二份":
        avg = (1 + r.a) / 2
        return [f"{r.text}：买 1 份不优惠；同一款买 2 份平均 {zhe(avg, 1)}；买 3 份 {zhe(2 + r.a, 3)}；买 4 份 {zhe(2 + 2 * r.a, 4)}"]
    if r.kind == "买送":
        return [f"{r.text}：拿 {int(r.a + r.b)} 份付 {int(r.a)} 份的钱，相当于 {zhe(r.a, r.a + r.b)}；只买 {int(r.a)} 份没有送的就不优惠"]
    if r.kind == "立减":
        return [f"{r.text}：每单少收 {money(r.a)} 元；单越小折扣越大（{money(r.a * 4)} 元的单相当于 {zhe(r.a * 3, r.a * 4)}）"]
    return [f"{r.text}：充的钱全部用完相当于 {zhe(r.a, r.a + r.b)}",
            "收预付款（充值卡）要把使用范围、有效期、退款办法写清楚，并给顾客留凭证；店要关门、转让时要能退余额"]


def apply_rules(rules: list[Rule], lines: list[Line]) -> tuple[Decimal, list[str]]:
    """按写的顺序叠加：先算按份的（第二份、买送），再按顺序算整单的。返回 (实付, 每一步的说明)。"""
    steps = []
    amounts = [l.amount for l in lines]
    for r in (x for x in rules if x.per_line):
        for k, l in enumerate(lines):
            if r.kind == "第二份" and l.qty >= 2:
                cut = l.item.price * (1 - r.a) * (l.qty // 2)
            elif r.kind == "买送":
                free = (l.qty // int(r.a + r.b)) * int(r.b)
                cut = l.item.price * free
            else:
                cut = Decimal(0)
            if cut:
                amounts[k] -= cut
                steps.append(f"{r.text}：{l.item.label} 少 {money(cut)}")
        if not any(s.startswith(r.text) for s in steps):
            steps.append(f"{r.text}：这单没有符合条件的（同一款要买够份数）")
    total = sum(amounts, Decimal(0))
    for r in (x for x in rules if not x.per_line):
        before = total
        if r.kind == "满减":
            total = total - r.b if total >= r.a else total
        elif r.kind == "每满减":
            total = total - (total // r.a) * r.b
        elif r.kind == "折扣":
            total = q2(total * r.a)
        elif r.kind == "立减":
            total = max(Decimal(0), total - r.a)
        elif r.kind == "充送":
            total = q2(total * r.a / (r.a + r.b))
        if total == before:
            steps.append(f"{r.text}：{money(before)} 元没到门槛，不优惠")
        elif r.kind == "充送":
            steps.append(f"{r.text}：用充值卡付，相当于实收 {money(total)}（按充的钱折算）")
        else:
            steps.append(f"{r.text}：{money(before)} → {money(total)}")
    return q2(total), steps


def margin_lines(pay: Decimal, lines: list[Line], fee_pct: Decimal | None) -> list[str]:
    out = []
    got = pay
    if fee_pct:
        fee = q2(pay * fee_pct / 100)
        got = pay - fee
        out.append(f"平台抽成按实付的 {money(fee_pct)}%：{money(fee)} 元，到手 {money(got)} 元（抽成比例以你和平台签的为准）")
    cost, miss = cost_of(lines)
    if cost is None:
        out.append(f"缺成本，毛利没算：{'、'.join(dict.fromkeys(miss))}（在价目表「成本」列补上）")
        return out
    m = got - cost
    rate = f"{q2(m / got * 100)}%" if got else "—"
    out.append(f"成本 {money(cost)} 元 → 毛利 {money(m)} 元（毛利率 {rate}）" + ("　✗ 这单亏本" if m < 0 else ""))
    return out


def combo_report(lines: list[Line], price: Decimal, orig: Decimal | None, fee_pct: Decimal | None, name: str = "套餐"):
    """返回 (说明行, 问题 [(级别, 说明)])。"""
    total = sum((l.amount for l in lines), Decimal(0))
    rows = [f"{name}：{order_text(lines)}",
            f"单点合计 {money(total)} 元；套餐价 {money(price)} 元，{zhe(price, total)}，省 {money(total - price)} 元"]
    probs = []
    if price >= total:
        probs.append(("⚠", f"套餐价 {money(price)} 不比单点合计 {money(total)} 便宜"))
    if orig is not None:
        if orig == total:
            rows.append(f"写的原价 {money(orig)} 元：和单点合计一致 ✓")
        else:
            probs.append(("✗", f"写的原价 {money(orig)} 元和单点合计 {money(total)} 元对不上。套餐的原价写单点合计；"
                          "写别的数要是这个套餐前 7 天里真卖过的价（明码标价和禁止价格欺诈规定第十六条）"))
        if orig <= price:
            probs.append(("✗", f"原价 {money(orig)} 不比套餐价 {money(price)} 高"))
    sold = [l.item.label for l in lines if l.item.sold_out]
    if sold:
        probs.append(("⚠", f"套餐里有标了售罄的：{'、'.join(sold)}"))
    rows += margin_lines(price, lines, fee_pct)
    return rows, probs


# ---------------------------------------------------------------- 节日和星期

def holidays() -> dict:
    return json.loads((ASSETS / "holidays.json").read_text(encoding="utf-8"))


def wk(d: dt.date) -> str:
    return "周" + WEEK[d.weekday()]


def calendar(start: dt.date, end: dt.date) -> tuple[list[str], list[str]]:
    """返回 (按日期排的行, 说明)。"""
    if end < start:
        raise UserError("结束日期在开始日期前面")
    if (end - start).days > 400:
        raise UserError("一次最多查 400 天")
    h = holidays()
    lo, hi = (dt.date.fromisoformat(x) for x in h["范围"])
    notes = []
    if start < lo or end > hi:
        notes.append(f"{lo.year}～{hi.year} 年以外的放假安排没有收录（国务院一般在前一年 11 月公布），那几天只列周末，"
                     "放假调休以国务院办公厅的通知为准")
    by_day: dict[str, list[dict]] = {}
    for x in h["日子"]:
        by_day.setdefault(x["date"], []).append(x)
    rows, weekends, srcs = [], [], set()
    d = start
    while d <= end:
        hits = by_day.get(d.isoformat(), [])
        workday = any(x["kind"] == "补班" for x in hits)
        off = any(x["kind"] == "放假" for x in hits)
        if d.weekday() >= 5 and not workday and not off:
            weekends.append(d)
        for x in hits:
            srcs.add(x["src"])
        if hits:
            rows.append(f"{d.isoformat()} {wk(d)}　" + "；".join(x["name"] for x in hits))
        d += dt.timedelta(days=1)
    if weekends:
        notes.append(f"普通周末 {len(weekends)} 天（不含放假和调休上班的）：" + "、".join(f"{x.month}/{x.day} {wk(x)}" for x in weekends))
    for s in sorted(srcs):
        notes.append(f"出处 · {h['出处'][s]}")
    return rows, notes


# ---------------------------------------------------------------- 要发出去的文字

PLATFORMS = {
    "通用": {}, "朋友圈": {"fold": 180}, "小红书": {"title": 20, "body": 1000},
    "点评回复": {"reply": True}, "美团回复": {"reply": True}, "外卖回复": {"reply": True},
    "团购": {}, "海报": {}, "活动方案": {"owner": True},
}
PLATFORM_ALIAS = {"大众点评": "点评回复", "点评": "点评回复", "差评回复": "点评回复", "回复": "点评回复", "美团": "美团回复",
                  "饿了么": "外卖回复", "外卖": "外卖回复", "抖音": "团购", "抖音团购": "团购", "美团团购": "团购", "方案": "活动方案"}


def norm_platform(s: str | None) -> str:
    s = (s or "通用").strip()
    s = PLATFORM_ALIAS.get(s, s)
    if s not in PLATFORMS:
        raise UserError(f"平台「{s}」不认识，可以写：{'、'.join(PLATFORMS)}")
    return s


DATE_RX = re.compile(r"(?:(\d{4})\s*[年./-]\s*)?(\d{1,2})\s*[月./]\s*(\d{1,2})\s*[日号]?"
                     r"(?:\s*[（(]?\s*(?:周|星期|礼拜)([一二三四五六日天])\s*[）)]?)?")
RANGE_TAIL = re.compile(r"\s*(?:至|到|~|～|-|—|－)\s*(\d{1,2})\s*[日号]\s*[（(]\s*(?:周|星期|礼拜)([一二三四五六日天])\s*[）)]")
ORDER_NO = re.compile(r"(?:订单号?|单号|取餐号|流水号|运单号)\s*[：:#]?\s*([A-Za-z]{0,3}\d[\d\- ]{5,})")
LONG_DIGITS = re.compile(r"(?<![\d.])\d{14,}(?![\d.])")
PRIZE = re.compile(r"(?:抽奖|奖品|一等奖|特等奖|头奖|大奖|最高奖|奖金|幸运奖)[^。！？!?\n]{0,24}?(?:价值|现金|奖金|红包)?\s*(\d+(?:\.\d+)?)\s*(万元|万|元)")
URGENT = re.compile(r"限时|限量|仅剩|只剩|最后\s*\d+\s*(?:份|个|名|天|小时)|名额有限|售完即止|卖完为止|倒计时|仅此一天")
ORIG_WORD = re.compile(r"原价|划线价|门市价|平时价|日常价")
PRICE_NEAR = re.compile(r"(?:¥|￥)\s*(\d+(?:\.\d+)?)|(\d+(?:\.\d+)?)\s*(?:元|块)")
BLAME = re.compile(r"不可能|绝不可能|绝对没有|肯定不是我们|跟我们没关系|和我们无关|你自己的问题|栽赃|讹人|讹钱|恶意差评|同行(?:派来|找来|雇)")
INCIDENT = re.compile(r"头发|异物|虫子|吃出.{0,4}虫|苍蝇|蟑螂|玻璃|钢丝|铁丝|塑料片|指甲|拉肚子|腹泻|肚子疼|胃疼|呕吐|吐了|食物中毒|"
                      r"过敏|起疹|烫伤|烫到|划伤|割伤|摔倒|滑倒|受伤|去了医院|住院|掉头发|头皮(?:红|痛|疼|烂)|染发.{0,4}(?:过敏|痒)")
INCIDENT_TIPS = [
    "先私信或打电话联系顾客，问清楚哪天、哪个订单、现在身体怎么样",
    "留好当天的留样、进货单据、监控和订单记录",
    "评论区只表态会处理、请对方私信，不在评论区争对错，也不说「不可能」",
    "谁的责任这里不判断；顾客说身体不舒服的，请他先去医院，票据留好",
]
WHO = re.compile(r"[王李张刘陈杨黄赵吴周徐孙马朱胡郭何高林罗郑梁谢宋唐许韩冯邓曹彭曾肖田董袁潘于蒋蔡余杜叶程苏魏吕丁任沈姚卢姜崔钟谭陆汪范金石廖贾夏韦付方白邹孟熊秦邱江尹薛闫段雷侯龙史陶黎贺顾毛郝龚邵万钱严覃武戴莫孔向汤]"
                 r"(?:女士|先生|小姐|阿姨|大哥|大姐|老师|同学)")


def plain_len(text: str) -> int:
    t = strip_comments(text)
    t = re.sub(r"^\s{0,3}(?:#{1,6}\s+|>\s?|[-*+]\s+|\d+[.)、]\s+)", "", t, flags=re.M)
    t = t.replace("**", "").replace("__", "").replace("`", "")
    return len(re.sub(r"\s+", "", t))


def sections_of(text: str) -> list[tuple[str, str]]:
    """按 # 标题分段；没有标题就整篇一段。"""
    parts, head, buf = [], "", []
    for ln in text.splitlines():
        m = re.match(r"^\s{0,3}#{1,6}\s+(.+)$", ln)
        if m:
            if "".join(buf).strip():
                parts.append((head, "\n".join(buf)))
            head, buf = m.group(1).strip(), []
        else:
            buf.append(ln)
    if "".join(buf).strip():
        parts.append((head, "\n".join(buf)))
    return parts or [("", text)]


def date_items(text: str, today: dt.date) -> list[tuple[str, str, str]]:
    out = []
    t = text
    for m in DATE_RX.finditer(t):
        y, mo, d, w = m.group(1), int(m.group(2)), int(m.group(3)), m.group(4)
        if not (1 <= mo <= 12 and 1 <= d <= 31):
            continue
        if not y and not w and not re.search(r"[月日号]", m.group(0)):
            continue  # 「3.5」「10/15」这类不一定是日期，没写星期就不管
        yr = int(y) if y else today.year
        try:
            day = dt.date(yr, mo, d)
            if not y and (today - day).days > 60:
                day = dt.date(yr + 1, mo, d)
        except ValueError:
            out.append(("✗", "日期", f"「{m.group(0).strip()}」没有这一天"))
            continue
        checks = [(day, w, m.group(0).strip())]
        tail = RANGE_TAIL.match(t, m.end())
        if tail:
            try:
                d2 = dt.date(day.year, mo, int(tail.group(1)))
                checks.append((d2, tail.group(2), f"{mo}月{tail.group(0).strip()}"))
            except ValueError:
                out.append(("✗", "日期", f"「{tail.group(0).strip()}」没有这一天"))
        for dd, ww, frag in checks:
            if ww and (WEEK.index("日" if ww == "天" else ww) != dd.weekday()):
                out.append(("✗", "日期", f"「{frag}」：{dd.isoformat()} 是{wk(dd)}，不是周{ww}"))
        if day < today:
            out.append(("⚠", "日期", f"「{m.group(0).strip()}」已经过去了（今天 {today.isoformat()}）；跨年的活动写上年份"))
    return out


@dataclass
class Report:
    items: list[tuple[str, str, str]] = field(default_factory=list)   # (级别, 位置, 说明)，级别 ‼ / ✗ / ⚠ / ·
    asks: list[str] = field(default_factory=list)
    tips: list[str] = field(default_factory=list)

    @property
    def danger(self) -> bool:
        return any(i[0] == "‼" for i in self.items)

    @property
    def bad(self) -> int:
        return sum(i[0] in ("‼", "✗") for i in self.items)

    def code(self) -> int:
        return 3 if self.danger else 2 if self.bad else 0


def _line(text: str, pos: int) -> str:
    return f"第 {text.count(chr(10), 0, max(0, pos)) + 1} 行"


def check_copy(text: str, platform: str = "通用", shop: dict | None = None, menu: Menu | None = None,
               today: dt.date | None = None, review: str | None = None) -> Report:
    import zy_life
    import zy_privacy
    today = today or dt.date.today()
    platform = norm_platform(platform)
    cfg = PLATFORMS[platform]
    shop = shop or {k: "" for k in SHOP_FIELDS}
    rep = Report()
    add = lambda *x: rep.items.append(x)  # noqa: E731
    body = strip_comments(text)

    ph = placeholders(body)
    if ph:
        add("✗", "待填写", f"还有 {len(ph)} 处：" + "；".join(dict.fromkeys(ph)))

    for i in zy_life.check_text(body, "shop", [LAWS], for_sending=not cfg.get("owner")):
        if i.kind.startswith("flag:"):
            add("‼", f"第 {i.line} 行", f"{i.kind[5:]}：{i.fix}")
        else:
            add("✗", f"第 {i.line} 行", f"「{(i.word or i.snippet).strip()}」：{i.why}。{i.fix}")

    for w in banned_phrases(shop):
        p = body.find(w)
        if p >= 0:
            add("✗", _line(body, p), f"「{w}」：店铺.md 里写了不想说这个")

    own_phone = re.sub(r"\D", "", shop.get("电话", ""))
    own_addr = shop.get("地址", "")
    reply = cfg.get("reply")
    for f in zy_privacy.detect(body):
        where = _line(body, f.start)
        digits = re.sub(r"\D", "", f.value)
        if f.kind in ("手机", "电话") and own_phone and digits and (digits in own_phone or own_phone.endswith(digits[-7:])):
            continue
        if f.kind == "地址" and own_addr and f.value in own_addr:
            continue
        if f.kind in ("身份证", "银行卡", "密钥", "证件", "车牌"):
            add("✗", where, f"有{f.why}（{zy_privacy.mask(f.value, f.kind)}）：发出去的文字里不能有，删掉")
        elif f.kind in ("手机", "电话", "地址", "邮箱", "账号"):
            if reply:
                add("✗", where, f"回复里有{f.why}（{zy_privacy.mask(f.value, f.kind)}）：顾客的信息不能出现在公开回复里；店里的电话请写进 店铺.md")
            else:
                add("⚠", where, f"有{f.why}（{zy_privacy.mask(f.value, f.kind)}）：是店里对外公开的就写进 店铺.md 的电话或地址，不是就删掉")
        elif f.kind == "称呼" and reply:
            add("⚠", where, f"「{f.value}」：公开回复里别带顾客的姓，写「您」就行")
    for m in ORDER_NO.finditer(body):
        add("✗", _line(body, m.start()), f"有订单号（{zy_privacy.mask(m.group(1).strip(), '账号')}）：公开的文字里不写订单号，请顾客私信")
    for m in LONG_DIGITS.finditer(body):
        if not any(m.start() >= o.start() and m.end() <= o.end() for o in ORDER_NO.finditer(body)):
            add("⚠", _line(body, m.start()), f"有一串 {len(m.group())} 位数字，像订单号或卡号：确认能公开，不然删掉")
    if reply:
        for m in WHO.finditer(body):
            add("⚠", _line(body, m.start()), f"「{m.group()}」：公开回复里别带顾客的姓，写「您」就行")
        for m in BLAME.finditer(body):
            add("⚠", _line(body, m.start()), f"「{m.group()}」：评论区先别下结论，写会去查、请对方私信；查清楚了再说")

    for lv, wh, msg in date_items(body, today):
        add(lv, wh, msg)

    for m in PRIZE.finditer(body):
        v = D(m.group(1)) * (10000 if m.group(2).startswith("万") else 1)
        if v > 50000:
            add("✗", _line(body, m.start()), f"「{m.group(0).strip()}」：抽奖的最高奖不能超过 5 万元（反不正当竞争法第十一条）")
    if re.search(r"抽奖|有奖", body):
        rep.asks.append("有抽奖：奖品种类、数量、怎么抽、怎么兑都写清楚，活动开始后不改（反不正当竞争法第十一条）")

    if menu:
        names = sorted({i.name for i in menu.items if len(i.name) >= 2 and i.price is not None}, key=len, reverse=True)
        taken: list[tuple[int, int]] = []
        for nm in names:
            its = [i for i in menu.items if i.name == nm and i.price is not None]
            for m in re.finditer(re.escape(nm), body):
                if any(a <= m.start() < b for a, b in taken):
                    continue
                taken.append((m.start(), m.end()))
                win = body[m.end():m.end() + 24].split("\n")[0]
                is_orig = bool(ORIG_WORD.search(win))
                pm = PRICE_NEAR.search(win)
                if not pm:
                    continue
                v = D(pm.group(1) or pm.group(2))
                ok_prices = {i.price for i in its} | {i.orig for i in its if i.orig}
                ok_origs = {i.price for i in its} | {i.orig for i in its if i.orig}
                if is_orig and ORIG_WORD.search(win[:pm.start() + 1]) and v not in ok_origs:
                    add("✗", _line(body, m.start()), f"「{nm}」原价写 {money(v)} 元，价目表上是 {'/'.join(money(i.price) for i in its)} 元："
                        "原价要写平时真实卖的价")
                elif v not in ok_prices:
                    add("⚠", _line(body, m.start()), f"「{nm}」写 {money(v)} 元，价目表上是 {'/'.join(money(i.price) for i in its)} 元："
                        "是活动价就写清楚活动时间，不是就改成一致")
    om = ORIG_WORD.search(body)
    if om:
        rep.asks.append(f"写了「{om.group()}」：原价要是降价前 7 天内真实卖过的最低价，不能临时抬高再打折"
                        "（明码标价和禁止价格欺诈规定第十六、十七条）；拿不准就不写原价，只写现价")
    u = URGENT.search(body)
    if u:
        rep.asks.append(f"「{u.group()}」：限时、限量要是真的，到点或卖完要撤下、改掉")

    for head, sec in sections_of(body):
        tag = f"「{head}」" if head else "全文"
        n = plain_len(sec)
        if cfg.get("title"):
            first = next((l.strip() for l in sec.splitlines() if l.strip()), "")
            first = re.sub(r"^(?:标题[：:])", "", first)
            if plain_len(first) > cfg["title"]:
                add("⚠", tag, f"第一行当标题有 {plain_len(first)} 字：小红书标题常见上限 {cfg['title']} 字，以发布页为准")
            if n > cfg["body"]:
                add("⚠", tag, f"{n} 字：普通笔记正文常见上限 {cfg['body']} 字，以发布页为准")
        if cfg.get("fold") and n > cfg["fold"]:
            add("·", tag, f"{n} 字：朋友圈超过五六行会折叠成「全文」，重要的放前两行")
        if reply:
            if n > 300:
                add("⚠", tag, f"{n} 字：回复太长没人看完，100～200 字最好")
            elif n < 15:
                add("⚠", tag, f"只有 {n} 字：太短像敷衍，说清楚会怎么处理")
    if reply and re.search(r"微信|vx|VX|加我|私加", body):
        add("·", "联系方式", "平台可能隐藏或删掉回复里的微信号、电话，写「请私信我们」更稳")

    if review:
        if INCIDENT.search(review):
            hit = INCIDENT.search(review).group()
            rep.tips.append(f"顾客的评价提到「{hit}」：")
            rep.tips += INCIDENT_TIPS
            if re.search(r"过敏|起疹", review):
                rep.tips.append("说过敏的，问清楚吃了哪样、对什么过敏；以后在菜单备注里标出常见过敏原（花生、虾、奶、蛋这类）")
        for kind, word, msg in zy_life.red_flags(review):
            add("‼", "顾客的评价", f"{kind}（「{word}」）：{msg}")
    order = {"‼": 0, "✗": 1, "⚠": 2, "·": 3}
    lineno = lambda w: int(m.group(1)) if (m := re.match(r"第 (\d+) 行", w)) else 0  # noqa: E731
    seen, out = set(), []
    for it in sorted(rep.items, key=lambda x: (order[x[0]], lineno(x[1]))):
        if it not in seen:
            seen.add(it)
            out.append(it)
    rep.items = out
    return rep


# ---------------------------------------------------------------- 海报文件夹（交给营销海报出图）

POSTER_HEAD = """# 海报

<!--
由小商户工具按 店铺.md、价目表和这次活动生成，格式和营销海报一样：每项一行，「- 项：内容」。
改完用营销海报的 check 核对、render 出图。价格、原价、时间会交给本人逐项确认。
-->
"""


def poster_spec(shop: dict, kind: str, title: str, hl: str = "", tag: str = "", sub: str = "", points=(),
                time: str = "", price: str = "", orig: str = "", cta: str = "", qr: str = "", sizes: str = "") -> str:
    place = " · ".join(x for x in (shop.get("店名"), shop.get("地址")) if x)
    foot = "　".join(x for x in (f"营业时间 {shop['营业时间']}" if shop.get("营业时间") else "",
                                 f"电话 {shop['电话']}" if shop.get("电话") else "") if x)
    rows = [("类型", kind), ("尺寸", sizes or ("竖版、方图、小红书" if kind == "活动海报" else "方图、竖版")),
            ("标题", title), ("重点", hl), ("角标", tag), ("副标题", sub)]
    rows += [("要点", p) for p in points if p]
    rows += [("时间", time), ("地点", place if kind == "活动海报" else ""), ("价格", price), ("原价", orig), ("行动", cta),
             ("二维码", qr), ("底部", foot)]
    return POSTER_HEAD + "\n" + "".join(f"- {k}：{v}\n" for k, v in rows if v or k in ("重点", "副标题"))


def poster_facts(shop_md: str, menu: Menu | None, extra: list[str]) -> str:
    out = ["# 资料", "", "<!-- 小商户工具生成：店铺.md、价目表和这次活动的数字，海报上的数字要在这里找得到。 -->", "",
           "## 店铺", "", strip_comments(shop_md).strip(), ""]
    if extra:
        out += ["## 这次活动", "", *[f"- {x}" for x in extra], ""]
    if menu:
        out += ["## 价目表", ""]
        out += [f"- {i.cat} · {i.label}：{i.price_raw} 元" + (f"（原价 {i.orig_raw} 元）" if i.orig_raw else "") for i in menu.items]
        out.append("")
    return "\n".join(out)


def find_social_poster() -> Path | None:
    import os
    cands = [HERE.parent.parent / "zhiyan-social-poster" / "scripts" / "social_poster.py"]
    home = Path(os.environ.get("CODEX_HOME") or Path.home() / ".codex")
    cands += [home / "skills" / "zhiyan-social-poster" / "scripts" / "social_poster.py",
              Path.home() / ".agents" / "skills" / "zhiyan-social-poster" / "scripts" / "social_poster.py"]
    return next((c for c in cands if c.is_file()), None)
