"""合同与报价单体检：合同按条拆开、查缺项和要留意的句子；装修报价单查算术、重复、模糊、单价不一、漏项，多家报价并排比较。

  clauses 合同（打码版）.md [--type rent|reno|auto]   写「合同体检_条款.md」；退出码 0 没发现问题，2 有要问的
  quote 报价.xlsx [报价2.xlsx ...] [--out 文件夹]      写「报价体检.md」（多份时含并排比较）；退出码同上
  doctor
报价单支持 xlsx、csv、docx（表格）、md 表格、pdf（文字版，按行识别）。
"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import zy_privacy as zp  # noqa: E402


def _n(s: str) -> str:
    return unicodedata.normalize("NFKC", s or "")


def _mask(s: str) -> str:
    out = s
    for f in sorted(zp.detect(s), key=lambda f: -f.start):
        if f.tier != "suspect" and f.kind not in ("单位", "IP", "坐标"):
            out = out[:f.start] + zp.mask(f.value, f.kind) + out[f.end:]
    return out


def _cut(s: str, n: int = 80) -> str:
    s = re.sub(r"\s+", " ", s).strip()
    return s if len(s) <= n else s[:n] + "…"

# ================================================================ 合同条款

_CN = "一二三四五六七八九十百零〇两"
_CLAUSE_HEAD = re.compile(rf"^\s*(?:第[{_CN}\d]+条|[{_CN}]+[、.．]|[(（][{_CN}\d]+[)）]|\d+(?:\.\d+)*[、.．)](?!\d))")

CHECK = {
    "rent": [
        ("房屋地址和面积", [r"地址|坐落|位于", r"面积|平方米|㎡|m2"], "写清楚是哪套房、多大，避免交房时对不上"),
        ("出租人身份和产权", [r"产权|房产证|不动产权|权属|所有权|房屋所有人|业主"], "签前看房产证原件和身份证原件，核对出租人是不是产权人；不是的话要有产权人授权委托书"),
        ("租期起止", [r"租期|租赁期限|租赁期"], "写清楚哪天起、哪天止"),
        ("租金和付款方式", [r"租金", r"支付|付款|押.付.|每月|季付|半年付|转账"], "金额、几个月一付、付到哪个账户、哪天前付"),
        ("押金和退还", [r"押金|保证金", r"退|扣"], "押金多少、什么情况下扣、退租后几天内退"),
        ("水电燃气物业网费", [r"水费|电费|燃气|物业费|网费|暖气|取暖"], "哪些费用谁付、按什么价、交房时的表读数"),
        ("维修责任", [r"维修|修缮|修理"], "家电坏了、漏水谁修、谁付钱、多久修好"),
        ("提前解约", [r"提前.{0,4}(?:解除|退租|解约|终止|收回)"], "双方谁想提前走，要提前多久说、赔多少"),
        ("转租", [r"转租|分租"], "能不能转租，需不需要房东书面同意"),
        ("交房清单", [r"清单|附件|家具|家电|设施|读数|水表|电表"], "家具家电、钥匙、表读数列清单，交房时拍照"),
        ("违约责任", [r"违约"], "一方违约怎么赔，双方是否对等"),
        ("续租", [r"续租|续签|续约|期满"], "到期能不能续、涨不涨租、提前多久说"),
        ("争议解决", [r"争议|纠纷", r"协商|仲裁|法院|诉讼"], "闹矛盾时怎么解决、去哪里解决"),
    ],
    "reno": [
        ("总价和计价方式", [r"总价|合同价|工程造价|合同金额|总金额|工程款"], "总价多少，是包干还是按实际结算"),
        ("付款节点", [r"付款|支付|首付|首期|进度款", r"开工|中期|水电|竣工|验收|尾款"], "分几次付、每次付多少、付款前要完成什么"),
        ("工期", [r"工期|开工日期|竣工日期|完工"], "几号开工、几号完工、一共多少天"),
        ("工期延误责任", [r"延期|逾期|延误|拖期", r"违约金|赔偿|每日|每天"], "拖工期怎么赔"),
        ("材料品牌型号", [r"品牌|型号|规格|材料清单|甲供|乙供|主材|辅材"], "主要材料写清品牌、型号、等级，谁采购"),
        ("增项和变更", [r"增项|变更|签证|增加项目|追加|减项"], "加项目要不要书面确认、怎么计价"),
        ("验收", [r"验收"], "分几次验收（隐蔽工程、中期、竣工）、按什么标准"),
        ("保修", [r"保修|质保"], "保修多久，防水、水电是否单独约定"),
        ("防水和闭水试验", [r"防水|闭水"], "卫生间、厨房、阳台防水做几遍、闭水试验多少小时"),
        ("垃圾清运和成品保护", [r"垃圾|清运|成品保护"], "装修垃圾谁运、门窗地面怎么保护"),
        ("安全和损坏责任", [r"安全|损坏|事故|邻居|物业"], "施工中出事故、弄坏邻居家谁负责"),
        ("图纸和报价单作为附件", [r"图纸|报价单|预算书|附件"], "报价单、设计图要作为合同附件，双方签字"),
        ("违约责任", [r"违约"], "双方违约怎么赔，是否对等"),
        ("争议解决", [r"争议|纠纷", r"协商|仲裁|法院|诉讼"], "闹矛盾时怎么解决"),
    ],
}

RISK = [
    ("all", r"最终解释权", "「最终解释权」归一方", "条款意思有争议时，不是一方说了算；签前问清楚指的是哪些内容，能删就删"),
    ("all", r"不承担任何(?:责任|赔偿|损失)|概不负责|一概不负责", "一方完全免责", "问清楚：什么情况下他也不负责？能否改成「因一方过错造成的由过错方承担」"),
    ("all", r"(?:一切|所有|全部|任何)[^，。；]{0,10}(?:责任|费用|损失|损坏|维修)[^，。；]{0,8}(?:由|归)(?:乙方|承租人|丙方|你方|业主|发包方)",
     "费用或责任全部压给一方", "问清楚具体包括什么；正常使用的损耗、房屋本身的问题一般应由谁负责，写明"),
    ("all", r"(?:甲方|出租人|公司|承包方|乙方)[^，。；]{0,6}(?:有权|可以|可)[^，。；]{0,4}(?:随时|单方面?|无条件)", "一方可以单方面随时做某事",
     "问清楚什么情况下可以、要提前多久通知；最好双方对等"),
    ("all", r"视为[^，。；]{0,8}(?:同意|认可|放弃|验收合格|合格|自动|接受)", "「视为……」条款", "不说话、不签字就被当成同意，留意期限和条件"),
    ("all", r"以[^，。；]{0,8}(?:甲方|出租人|公司|乙方|承包方)[^，。；]{0,6}(?:认定|解释|判断|核定|确认)为准", "由一方单独认定", "改成双方共同确认，或拍照、书面记录为准"),
    ("all", r"无论[^，。；]{0,10}(?:任何|何种)?原因", "「无论何种原因」", "把例外情况（对方违约、不可抗力）写进去"),
    ("all", r"自动续(?:约|租|期|签)", "自动续约", "问清楚续约的条件、价格、怎么取消"),
    ("all", r"(?:不予|概不|一律不|不再)退(?:还|款)?|不退(?:还|款)?|没收", "钱交了不退", "问清楚哪些情况不退、能否按实际损失扣"),
    ("rent", r"(?:押金|保证金)[^。；]{0,20}(?:抵|充抵|冲抵)[^。；]{0,6}(?:租金|房租)", "押金能不能抵房租", "写清楚押金能否抵最后一期房租，免得产生纠纷"),
    ("rent", r"(?:甲方|出租人|房东)[^，。；]{0,10}(?:随时|可以|有权)[^，。；]{0,6}(?:进入|查看|检查)", "房东可以进屋", "约定要提前多久通知、本人在场"),
    ("rent", r"(?:涨价|调整租金|租金[^，。；]{0,6}(?:上调|调整|上涨))", "租期内调租金", "租期内租金一般应固定；问清楚什么情况下调、调多少"),
    ("rent", r"中介费|服务费|佣金", "中介费或服务费", "问清楚谁付、多少、提前退租退不退"),
    ("rent", r"(?:电费|电价|水费|水价|燃气费)[^。；]{0,12}\d+(?:\.\d+)?\s*元", "水电单价写死了", "问清楚是不是按当地居民价；和物业缴费单核对一下"),
    ("reno", r"(?:按|以)(?:实际|现场)(?:发生|测量|用量|情况)?[^，。；]{0,6}(?:为准|结算|计算|计)|另计|另行(?:计算|收费|结算)|暂估|暂定|待定",
     "金额没有定死", "问清楚可能另收多少、怎么算，最好写一个上限"),
    ("reno", r"同等(?:品牌|档次|级别|质量)|同档次|等同品牌", "材料可以换「同等品牌」", "列出可以替换的具体品牌，换之前要你书面同意"),
    ("reno", r"(?:入住|使用|搬入)[^，。；]{0,6}视为[^，。；]{0,4}(?:验收|合格)", "入住就算验收合格", "验收要单独做、双方签字；入住不等于认可所有质量"),
]

_MONEY = r"(\d+(?:\.\d+)?)\s*(万|千)?\s*元"


def _money(v: str, unit: str | None) -> float:
    return float(v) * {"万": 10000, "千": 1000}.get(unit or "", 1)


def numbers_notes(text: str, kind: str) -> list[str]:
    t = _n(text)
    out = []
    rent = re.search(r"(?:月租金|租金)[^。；\d]{0,12}(?:每月|月)?[^。；\d]{0,4}" + _MONEY, t)
    dep = re.search(r"(?:押金|保证金)[^。；\d]{0,12}" + _MONEY, t)
    if rent and dep:
        r, d = _money(rent[1], rent[2]), _money(dep[1], dep[2])
        if r > 0:
            out.append(f"押金 {d:g} 元，相当于 {d / r:.1f} 个月租金（按月租 {r:g} 元算）。签前问清楚扣押金的条件和退押金的时间。")
    for m in re.finditer(r"(?:每日|每天|日|按日)[^。；\d]{0,8}(?:千分之|万分之|百分之)([零〇一二两三四五六七八九十\d.]+)", t):
        base = {"千": 1000, "万": 10000, "百": 100}[re.search(r"(千|万|百)分之", m[0])[1]]
        v = _cn(m[1])
        if v:
            out.append(f"「{_cut(m[0], 30)}」：按日计，折合一年约 {v / base * 365 * 100:.0f}%。问清楚有没有上限。")
    for m in re.finditer(r"(?:每日|每天|日)[^。；\d%]{0,8}(\d+(?:\.\d+)?)\s*[%％]", t):
        out.append(f"「{_cut(m[0], 30)}」：按日计，折合一年约 {float(m[1]) * 365:.0f}%。问清楚有没有上限。")
    for m in re.finditer(r"违约金[^。；]{0,30}?(?:总价|合同(?:总)?(?:价款|金额)|工程款|年租金|租金总额)[^。；\d]{0,6}(?:的)?\s*(\d+(?:\.\d+)?)\s*[%％]", t):
        out.append(f"违约金是总额的 {m[1]}%（「{_cut(m[0], 40)}」）。看看双方违约是不是一样的标准。")
    for m in re.finditer(r"违约金[^。；\d]{0,20}(\d+|[一二两三四五六])\s*个月(?:的)?(?:租金|房租)", t):
        out.append(f"违约金是 {m[1]} 个月租金（「{_cut(m[0], 40)}」）。看看房东提前收房是不是也赔同样多。")
    if kind == "reno":
        for m in re.finditer(r"(?:首期|首付|第一期|开工前|签约时|开工时)[^。；]{0,20}?(\d{2})\s*[%％]", t):
            if int(m[1]) >= 50:
                out.append(f"开工前就要付 {m[1]}%（「{_cut(m[0], 40)}」）。前期付得多，后面对施工质量的约束就少，可以问能否按进度多分几期。")
        for m in re.finditer(r"保修期?[^。；\d]{0,8}(\d+|[一二两三四五])\s*(个月|年)", t):
            out.append(f"保修 {m[1]}{m[2]}（「{_cut(m[0], 30)}」）。问清楚防水、水电管路是不是单独约定了更长的保修。")
    return out


def _cn(s: str) -> float | None:
    s = s.strip()
    if re.fullmatch(r"\d+(?:\.\d+)?", s):
        return float(s)
    d = {c: i for i, c in enumerate("零一二三四五六七八九")} | {"〇": 0, "两": 2}
    if s == "十":
        return 10.0
    if "十" in s:
        a, _, b = s.partition("十")
        return float((d.get(a, 1) if a else 1) * 10 + (d.get(b, 0) if b else 0))
    return float(d[s]) if s in d else None


@dataclass
class Clause:
    no: int
    head: str
    text: str


def split_clauses(text: str) -> list[Clause]:
    out, cur = [], None
    for line in text.splitlines():
        s = line.strip().lstrip("#").strip()
        if not s or re.fullmatch(r"〈第 \d+ 页〉|\|?[-| ]+\|?", s):
            continue
        if _CLAUSE_HEAD.match(s) or cur is None:
            cur = Clause(len(out) + 1, _cut(s, 30), s)
            out.append(cur)
        else:
            cur.text += "\n" + s
    return out


def guess_type(text: str) -> str:
    rent = len(re.findall(r"租金|出租人|承租人|押金|租赁", text))
    reno = len(re.findall(r"装修|装饰|施工|工期|发包|承包|竣工|材料", text))
    return "reno" if reno > rent else "rent"


def audit_contract(text: str, kind: str) -> dict:
    t = _n(text)
    flat = re.sub(r"\s+", "", t)
    missing = [(name, why) for name, pats, why in CHECK[kind] if not all(re.search(p, flat) for p in pats)]
    clauses = split_clauses(t)
    hits = []
    for c in clauses:
        body = re.sub(r"\s+", "", c.text)
        for scope, pat, title, ask in RISK:
            if scope not in ("all", kind):
                continue
            for m in re.finditer(pat, body):
                a, b = max(0, m.start() - 25), min(len(body), m.end() + 25)
                hits.append((c.no, title, ("…" if a else "") + body[a:b] + ("…" if b < len(body) else ""), ask))
                break
    return {"kind": kind, "clauses": clauses, "missing": missing, "hits": hits, "numbers": numbers_notes(t, kind)}


def write_contract_report(src: Path, res: dict, out_dir: Path) -> Path:
    kind = {"rent": "租房合同", "reno": "装修合同"}[res["kind"]]
    md = [f"# 合同体检（脚本初筛）：{src.stem}", "",
          f"> 按「{kind}」检查。这是关键词初筛，只用来提醒哪里要细看；每一处都要回到原文读，再用大白话讲给用户。", ""]
    md += ["## 缺的内容", ""]
    md += [f"- **{n}**：{w}" for n, w in res["missing"]] or ["- 常见的几项都写到了（是否写清楚仍要逐条看）。"]
    md += ["", "## 要留意的句子", "", "| 条 | 问题 | 原文 | 签前可以问 |", "|---|---|---|---|"]
    md += [f"| C{no} | {t} | {_mask(q).replace('|', '／')} | {a} |" for no, t, q, a in res["hits"]] or ["| | 没有发现常见的风险说法 | | |"]
    if res["numbers"]:
        md += ["", "## 数字换算", ""] + [f"- {_mask(x)}" for x in res["numbers"]]
    md += ["", "## 条款清单（逐条讲解时按这个编号）", "", "| 编号 | 开头 | 字数 |", "|---|---|---|"]
    md += [f"| C{c.no} | {_mask(c.head).replace('|', '／')} | {len(c.text)} |" for c in res["clauses"]]
    out = out_dir / "合同体检_条款.md"
    out.write_text("\n".join(md) + "\n", encoding="utf-8")
    return out

# ================================================================ 报价单

COLS = {
    "name": r"项目名称|工程项目|施工项目|项目内容|分项名称|名称|项目|品名|内容",
    "unit": r"^单位$|计量单位",
    "qty": r"数量|工程量|面积|用量",
    "price": r"综合单价|单价|报价",
    "amount": r"合价|金额|小计|总价|合计|费用",
    "note": r"备注|说明|工艺|做法|材料|品牌|规格",
}
_TOTAL = re.compile(r"^(?:小\s*计|合\s*计|总\s*计|总\s*价|工程总价|总造价|报价合计|直接费(?:合计)?|总金额)")
_FEE = re.compile(r"管理费|设计费|税金|税费|增值税|远程费|保险费|利润")
_WHOLE = re.compile(r"搬运|上楼|垃圾|清运|成品保护|保洁|开荒|全屋|整体|全房")
_VAGUE = re.compile(r"按实际|按实|实际发生|以实际|以现场|现场确定|另计|另行|暂估|暂定|待定|若干|见附件|视情况|根据情况")
_MATERIAL = re.compile(r"瓷砖|地砖|墙砖|地板|涂料|乳胶漆|腻子|防水|电线|线管|水管|PPR|ppr|开关|插座|石膏板|吊顶|板材|柜|龙骨|水泥|砂浆|洁具|马桶|龙头|门")
COMMON = [
    ("水电改造（电路）", r"电路|强电|弱电|布线|电线|水电"),
    ("水电改造（水路）", r"水路|给水|排水|水管|PPR|水电"),
    ("防水", r"防水"),
    ("闭水试验", r"闭水"),
    ("墙面基层处理", r"找平|批|腻子|基层|铲墙|界面剂"),
    ("开关插座安装", r"开关|插座|面板"),
    ("灯具安装", r"灯具|灯"),
    ("洁具五金安装", r"洁具|马桶|五金|龙头|地漏|安装"),
    ("成品保护", r"成品保护|保护"),
    ("垃圾清运", r"垃圾|清运"),
    ("材料搬运上楼", r"搬运|上楼"),
    ("管理费", r"管理费"),
    ("税金", r"税"),
    ("开荒保洁", r"保洁|开荒"),
]


@dataclass
class Item:
    src: str
    section: str
    name: str
    unit: str
    qty: float | None
    price: float | None
    amount: float | None
    note: str
    where: str
    is_total: bool = False
    extra: dict = field(default_factory=dict)


def _num(s) -> float | None:
    if s is None:
        return None
    if isinstance(s, (int, float)):
        return float(s)
    s = _n(str(s)).replace(",", "").replace("¥", "").replace("￥", "").replace("元", "").strip()
    m = re.fullmatch(r"-?\d+(?:\.\d+)?", s)
    return float(m[0]) if m else None


def _key(name: str) -> str:
    s = _n(name).lower()
    s = re.sub(r"[(（\[【][^)）\]】]*[)）\]】]", "", s)
    return re.sub(r"[\s\-—_·、,，.。:：;；/\\|]+", "", s)


def _tables(path: Path) -> list[tuple[str, list[list[str]]]]:
    ext = path.suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(str(path), data_only=True, read_only=True)
        return [(ws.title, [["" if v is None else str(v) for v in r] for r in ws.iter_rows(values_only=True)]) for ws in wb.worksheets]
    if ext == ".csv":
        raw = path.read_bytes()
        for enc in ("utf-8-sig", "gb18030"):
            try:
                return [(path.stem, list(csv.reader(io.StringIO(raw.decode(enc)))))]
            except UnicodeDecodeError:
                continue
        raise SystemExit(f"「{path.name}」编码认不出，请另存为 UTF-8 的 csv 或 xlsx。")
    if ext == ".docx":
        import docx
        out = []
        for i, t in enumerate(docx.Document(str(path)).tables, 1):
            rows = []
            for r in t.rows:
                seen, cells = set(), []
                for c in r.cells:
                    if id(c._tc) in seen:
                        continue
                    seen.add(id(c._tc))
                    cells.append(c.text.strip())
                rows.append(cells)
            out.append((f"表{i}", rows))
        return out
    if ext in (".md", ".txt"):
        text = zp.read_text_file(path)[0]
        out, cur, title = [], None, path.stem
        for line in text.splitlines():
            s = line.strip()
            if s.startswith("|"):
                cells = [c.strip() for c in s.strip("|").split("|")]
                if all(re.fullmatch(r":?-{2,}:?", c) for c in cells if c):
                    continue
                if cur is None:
                    cur = (title, [])
                    out.append(cur)
                cur[1].append(cells)
            else:
                cur = None
                if s.startswith("#"):
                    title = s.lstrip("#").strip() or title
        if out:
            return out
        return [(path.stem, _text_rows(text))]
    if ext == ".pdf":
        doc = zp.read_doc(path)
        return [(path.stem, _text_rows("\n".join(u.text for u in doc.units)))]
    raise SystemExit(f"「{path.name}」格式不支持，请另存为 xlsx 或 csv。")


_UNITS = r"㎡|m²|m2|平方米|平米|平方|米|延米|m|个|套|项|樘|组|处|只|块|根|张|扇|间|座|台|点|位|樘|副|卷|桶|袋|吨|天|工日"
_LINE = re.compile(rf"^\s*(?:\d+[.、]?\s+)?(\S.*?)\s+({_UNITS})\s+([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)(?:\s+(.*))?$")


def _text_rows(text: str) -> list[list[str]]:
    rows = [["名称", "单位", "数量", "单价", "合价", "备注"]]
    for line in _n(text).splitlines():
        m = _LINE.match(line)
        if m:
            rows.append([m[1], m[2], m[3], m[4], m[5], m[6] or ""])
        elif _TOTAL.match(line.strip()):
            nums = re.findall(r"\d[\d,]*(?:\.\d+)?", line)
            if nums:
                rows.append([re.match(r"\S+", line.strip())[0], "", "", "", nums[-1], ""])
        elif re.match(rf"^\s*(?:[一二三四五六七八九十]+[、.]|[A-Z][、.])\s*\S", line):
            rows.append([line.strip(), "", "", "", "", ""])
    return rows


def _header(rows) -> tuple[int, dict] | None:
    for i, r in enumerate(rows[:20]):
        cols = {}
        for j, c in enumerate(r):
            c = re.sub(r"\s+", "", _n(c))
            if not c or len(c) > 12:
                continue
            for k, pat in COLS.items():
                if k not in cols and re.search(pat, c) and not (k == "amount" and "单价" in c):
                    if k == "price" and re.search(r"主材|辅材|人工|材料", c):
                        cols.setdefault("price_parts", []).append(j)
                        break
                    cols[k] = j
                    break
        if "price" not in cols and cols.get("price_parts"):
            cols["price"] = cols["price_parts"]
        if "name" in cols and ("amount" in cols or "price" in cols) and len(cols) >= 3:
            return i, cols
    return None


def parse_quote(path: Path) -> tuple[list[Item], list[str]]:
    items, notes = [], []
    for title, rows in _tables(path):
        h = _header(rows)
        if not h:
            if any(any(c for c in r) for r in rows):
                notes.append(f"「{title}」没找到表头（项目名称、单位、数量、单价、合价），这一部分没检查。")
            continue
        hi, cols = h
        section = title
        get = lambda r, k: (r[cols[k]] if k in cols and not isinstance(cols[k], list) and cols[k] < len(r) else "")  # noqa: E731
        for ri, r in enumerate(rows[hi + 1:], hi + 2):
            name = _n(get(r, "name")).strip()
            if not name and not any(str(c).strip() for c in r):
                continue
            pc = cols.get("price")
            price = (sum(_num(r[j]) or 0 for j in pc if j < len(r)) or None) if isinstance(pc, list) else _num(get(r, "price"))
            qty, amount = _num(get(r, "qty")), _num(get(r, "amount"))
            filled = [c for c in r if str(c).strip()]
            if not name:
                name = next((str(c).strip() for c in filled if _num(c) is None), "")
            if _TOTAL.match(re.sub(r"\s+", "", name)):
                if amount is None:
                    amount = next((_num(c) for c in reversed(r) if _num(c) is not None), None)
                items.append(Item(path.name, section, name, "", None, None, amount, "", f"{title} 第 {ri} 行", True))
                continue
            if qty is None and price is None and amount is None:
                if name and len(filled) <= 2 and len(name) <= 30:
                    section = re.sub(r"^[一二三四五六七八九十\d]+[、.．]\s*", "", name) or section
                continue
            if _num(name) is not None or not name:
                continue
            items.append(Item(path.name, section, name, _n(get(r, "unit")).strip(), qty, price, amount,
                              _n(get(r, "note")).strip(), f"{title} 第 {ri} 行"))
    return items, notes


def audit_quote(items: list[Item]) -> dict:
    lines = [i for i in items if not i.is_total]
    out = {k: [] for k in ("math", "total", "dup", "overlap", "vague", "lump", "brand", "diff_price", "fees", "missing")}
    for i in lines:
        if i.qty is not None and i.price is not None and i.amount is not None:
            calc = i.qty * i.price
            if abs(calc - i.amount) > max(1.0, abs(i.amount) * 0.01):
                out["math"].append((i, f"{i.qty:g} × {i.price:g} = {calc:,.2f}，表里写的是 {i.amount:,.2f}，差 {i.amount - calc:+,.2f}"))
        if _VAGUE.search(i.name + i.note + i.unit):
            out["vague"].append((i, _VAGUE.search(i.name + i.note + i.unit)[0]))
        if i.unit in ("项", "套", "全屋", "全包") and (i.amount or 0) >= 2000 and not (_FEE.search(i.name) or _WHOLE.search(i.name)):
            out["lump"].append((i, f"按「{i.unit}」报 {i.amount:,.0f} 元"))
        if _MATERIAL.search(i.name) and not i.note and not re.search(r"[A-Za-z]{2,}|品牌|型号|牌|系列|\d+\s*(?:mm|厘|cm)", i.name, re.I):
            out["brand"].append((i, ""))
        if _FEE.search(i.name):
            pct = None if re.search(r"[%％]", i.name) else re.search(r"(\d+(?:\.\d+)?)\s*[%％]", i.note)
            out["fees"].append((i, f"{pct[1]}%" if pct else ""))
    seen: dict[tuple, Item] = {}
    whole: dict[str, Item] = {}
    for i in lines:
        k = _key(i.name)
        if not k:
            continue
        if (i.section, k) in seen:
            out["dup"].append((i, f"同一部分（{i.section}）里和「{seen[(i.section, k)].name}」（{seen[(i.section, k)].where}）重复"))
        else:
            seen[(i.section, k)] = i
        if i.unit in ("项", "套", "全屋") or _FEE.search(i.name) or _WHOLE.search(i.name):
            if k in whole and whole[k].section != i.section:
                out["dup"].append((i, f"全屋性的项目，「{whole[k].section}」里也有（{whole[k].where}）"))
            whole.setdefault(k, i)
    names = {_key(i.name): i for i in lines}
    for i in lines:
        for inc in re.findall(r"(?:含|包含|包括)([^，。；,;)）]{2,12})", i.name + "，" + i.note):
            for part in re.split(r"[、及和与/]", inc):
                pk = _key(part)
                if len(pk) < 2:
                    continue
                for k2, j in names.items():
                    if j is not i and pk in k2 and j.section == i.section:
                        out["overlap"].append((i, f"「{i.name}」说含{part}，同一部分又单列了「{j.name}」（{j.where}）"))
    by_key: dict[tuple, list[Item]] = {}
    for i in lines:
        if i.price:
            by_key.setdefault((_key(i.name), i.unit), []).append(i)
    for (k, u), its in by_key.items():
        ps = sorted({i.price for i in its})
        if len(ps) > 1 and ps[-1] > ps[0] * 1.3:
            out["diff_price"].append((its[0], "；".join(dict.fromkeys(f"{i.section} {i.price:g} 元/{u or '单位'}" for i in its))))
    for t in [i for i in items if i.is_total and i.amount is not None]:
        sec = [i for i in lines if i.section == t.section and i.src == t.src and i.amount is not None]
        allin = [i for i in lines if i.src == t.src and i.amount is not None]
        s_sec, s_all = sum(i.amount for i in sec), sum(i.amount for i in allin)
        if re.match(r"小\s*计", t.name):
            if sec and abs(s_sec - t.amount) > max(1.0, t.amount * 0.005):
                out["total"].append((t, f"这一部分各项加起来 {s_sec:,.2f}，小计写的是 {t.amount:,.2f}，差 {t.amount - s_sec:+,.2f}"))
        elif allin and abs(s_all - t.amount) > max(1.0, t.amount * 0.005) and abs(s_sec - t.amount) > max(1.0, t.amount * 0.005):
            out["total"].append((t, f"所有分项加起来 {s_all:,.2f}，「{t.name}」写的是 {t.amount:,.2f}，差 {t.amount - s_all:+,.2f}"
                                    "（如果合计里含管理费、税金等按比例算的费用，请对一下比例）"))
    flat = " ".join(i.name + " " + i.note for i in lines)
    out["missing"] = [n for n, pat in COMMON if not re.search(pat, flat, re.I)]
    return out


ISSUE_TITLES = [
    ("math", "数量 × 单价 和合价对不上", "让对方改正，或解释差在哪"),
    ("total", "小计、合计对不上", "让对方改正；合计按各项重新加一遍"),
    ("dup", "可能重复的项目", "问清楚是不是重复计算"),
    ("overlap", "说「含」了又单列的项目", "问清楚是不是重复收费"),
    ("vague", "数量或价格没定死", "问清楚最后可能多收多少、怎么算，最好写上限"),
    ("lump", "按「项」打包报价", "让对方拆开写清楚包括哪些工作、多少量"),
    ("diff_price", "同一项目单价不一样", "问清楚为什么不一样（材料、工艺不同还是写错了）"),
    ("brand", "材料没写品牌型号", "让对方写上品牌、型号、规格，免得到时换便宜的"),
]


def write_quote_report(paths: list[Path], out_dir: Path) -> tuple[Path, int]:
    md = ["# 装修报价单体检", "",
          "> 只核对报价单自身：算术、重复、模糊、单价前后不一、常见项目有没有写。不判断价格贵不贵——要看贵不贵，请多找两三家报价放在一起比，或者问当地的装修过的朋友、物业。", ""]
    n_issues, parsed = 0, []
    for p in paths:
        items, notes = parse_quote(p)
        parsed.append((p, items))
        lines = [i for i in items if not i.is_total]
        total = sum(i.amount or 0 for i in lines)
        md += [f"## {p.name}", "", f"识别到 {len(lines)} 项，分项金额加起来 {total:,.2f} 元。", ""]
        md += [f"- {x}" for x in notes]
        if not lines:
            md += ["没识别到分项。请确认表格有「项目名称、单位、数量、单价、合价」这样的表头，或另存为 xlsx 再试。", ""]
            continue
        res = audit_quote(items)
        for key, title, ask in ISSUE_TITLES:
            hits = res[key]
            if not hits:
                continue
            n_issues += len(hits) if key != "brand" else 1
            md += [f"### {title}（{len(hits)} 处）", "", f"签前：{ask}。", ""]
            for i, why in hits[:40]:
                md.append(f"- {i.where}「{_mask(_cut(i.name, 40))}」" + (f"：{_mask(why)}" if why else ""))
            if len(hits) > 40:
                md.append(f"- …… 还有 {len(hits) - 40} 处")
            md.append("")
        if res["fees"]:
            md += ["### 管理费、税金等费用", ""]
            md += [f"- {i.where}「{_cut(i.name, 30)}」" + (f" {why}" if why else "") + (f"，{i.amount:,.2f} 元" if i.amount else "") for i, why in res["fees"]]
            md += ["", "问清楚：按什么基数算、是否已经含在总价里、开不开发票。", ""]
        if res["missing"]:
            n_issues += 1
            md += ["### 报价里没看到的常见项目", "",
                   "下面这些没在报价单里看到。不一定是漏了（可能含在别的项里、或者你家不需要），签前逐项问清楚：是包含在哪一项里，还是到时另收钱。", ""]
            md += [f"- {x}" for x in res["missing"]] + [""]
    if len(parsed) > 1:
        md += compare_quotes(parsed)
    out = out_dir / "报价体检.md"
    out.write_text("\n".join(md) + "\n", encoding="utf-8")
    return out, n_issues


def compare_quotes(parsed: list[tuple[Path, list[Item]]]) -> list[str]:
    md = ["## 几家报价并排比较", "", "按项目名称对齐（名字写法不同的对不上，会各列一行）。单价为空表示这家没报这一项。", ""]
    head = "| 项目 | 单位 | " + " | ".join(f"{p.stem} 单价" for p, _ in parsed) + " | 最高 / 最低 |"
    md += [head, "|" + "---|" * (len(parsed) + 3)]
    table: dict[str, dict] = {}
    order = []
    for idx, (_, items) in enumerate(parsed):
        for i in items:
            if i.is_total or i.price is None:
                continue
            k = _key(i.name) + "|" + i.unit
            if k not in table:
                table[k] = {"name": i.name, "unit": i.unit, "p": {}}
                order.append(k)
            table[k]["p"].setdefault(idx, i.price)
    for k in order:
        row = table[k]
        ps = [row["p"].get(j) for j in range(len(parsed))]
        have = [x for x in ps if x]
        ratio = f"{max(have) / min(have):.1f} 倍" if len(have) > 1 and min(have) > 0 else ""
        md.append(f"| {_cut(row['name'], 24)} | {row['unit']} | " + " | ".join("" if x is None else f"{x:g}" for x in ps) + f" | {ratio} |")
    md += ["", "| 报价 | 分项合计 |", "|---|---|"]
    md += [f"| {p.stem} | {sum(i.amount or 0 for i in items if not i.is_total):,.2f} |" for p, items in parsed]
    md += ["", "单价差很多的，先问清楚材料品牌、工艺、包不包辅材，再比价格。", ""]
    return md

# ================================================================ 命令行


def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(prog="contract_tool.py")
    sub = ap.add_subparsers(dest="cmd", required=True)
    c = sub.add_parser("clauses")
    c.add_argument("file")
    c.add_argument("--type", default="auto", choices=["auto", "rent", "reno"])
    q = sub.add_parser("quote")
    q.add_argument("files", nargs="+")
    q.add_argument("--out")
    sub.add_parser("doctor")
    a = ap.parse_args(argv)
    if a.cmd == "doctor":
        for mod in ("openpyxl", "docx", "pypdfium2"):
            try:
                __import__(mod)
                print(f"{mod}：可用")
            except ImportError:
                print(f"{mod}：没装")
        return 0
    if a.cmd == "clauses":
        p = Path(a.file).expanduser()
        if p.suffix.lower() not in (".md", ".txt"):
            print("请先打码：zy_life.py scrub 合同文件，再对「（打码版）.md」运行 clauses。")
            return 1
        text = zp.read_text_file(p)[0]
        kind = guess_type(text) if a.type == "auto" else a.type
        res = audit_contract(text, kind)
        out = write_contract_report(p, res, p.parent)
        print(out.read_text(encoding="utf-8"))
        print(f"已写：{out}")
        return 2 if res["missing"] or res["hits"] else 0
    if a.cmd == "quote":
        paths = [Path(f).expanduser() for f in a.files]
        for p in paths:
            if not p.exists():
                print(f"找不到：{p.name}")
                return 1
        out_dir = Path(a.out).expanduser() if a.out else paths[0].parent
        out_dir.mkdir(parents=True, exist_ok=True)
        out, n = write_quote_report(paths, out_dir)
        print(out.read_text(encoding="utf-8"))
        print(f"已写：{out}")
        return 2 if n else 0
    return 1


if __name__ == "__main__":
    sys.exit(main())
